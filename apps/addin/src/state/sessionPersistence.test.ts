import { describe, expect, it, beforeEach } from "vitest";
import "fake-indexeddb/auto";
import {
  appendMessage,
  closeSessionStore,
  createSession,
  listSessions,
  loadMessages,
  purgeAllSessions,
  renameSession,
} from "./sessionStore.js";

/**
 * 端到端复现 UI 的实际调用序列。
 *
 * 单测覆盖了每个函数，这里验证的是**顺序**：
 * 关掉任务窗格再打开（closeSessionStore + 重新打开）后，数据是否真的还在。
 * 这正是"持久化"这个词的定义，也是用户唯一能感知到的部分。
 */

beforeEach(async () => {
  await closeSessionStore();
  await purgeAllSessions();
});

describe("任务窗格重开后历史仍在", () => {
  it("完整一轮对话后关闭连接，重新打开仍能读回", async () => {
    // —— 第一次打开任务窗格 ——
    const conversationId = "c_test_1";
    await createSession({ id: conversationId, documentId: "C:/thesis.docx" });
    await appendMessage({
      sessionId: conversationId,
      entry: { id: "u1", role: "user", content: "把正文引用设成上标", createdAt: "2026-12-02T10:00:00.000Z" },
      seq: 1000,
    });
    await appendMessage({
      sessionId: conversationId,
      entry: { id: "a1", role: "assistant", content: "找到了 5 处引用，已生成计划。", createdAt: "2026-12-02T10:00:05.000Z" },
      seq: 1001,
    });

    // —— 关闭任务窗格（连接关闭，模拟 WebView2 卸载）——
    await closeSessionStore();

    // —— 重新打开 ——
    const sessions = await listSessions();
    expect(sessions).toHaveLength(1);
    expect(sessions[0]?.title).toBe("把正文引用设成上标");
    expect(sessions[0]?.messageCount).toBe(2);

    const messages = await loadMessages(conversationId);
    expect(messages.map((m) => m.content)).toEqual([
      "把正文引用设成上标",
      "找到了 5 处引用，已生成计划。",
    ]);
  });

  it("多次会话互不干扰，按最近更新排序", async () => {
    await createSession({ id: "c1", now: "2026-12-01T09:00:00.000Z" });
    await createSession({ id: "c2", now: "2026-12-01T10:00:00.000Z" });
    await appendMessage({
      sessionId: "c1",
      entry: { id: "u1", role: "user", content: "旧对话", createdAt: "2026-12-01T09:00:00.000Z" },
      seq: 1,
      now: "2026-12-01T09:00:00.000Z",
    });
    await appendMessage({
      sessionId: "c2",
      entry: { id: "u2", role: "user", content: "新对话", createdAt: "2026-12-01T10:00:00.000Z" },
      seq: 2,
      now: "2026-12-01T10:00:00.000Z",
    });

    await closeSessionStore();

    const sessions = await listSessions();
    expect(sessions.map((s) => s.id)).toEqual(["c2", "c1"]);
    expect(await loadMessages("c1")).toHaveLength(1);
    expect(await loadMessages("c2")).toHaveLength(1);
  });

  it("重命名后重开仍是新名字", async () => {
    await createSession({ id: "c1" });
    await renameSession("c1", "第三章格式修复");
    await closeSessionStore();

    const sessions = await listSessions();
    expect(sessions[0]?.title).toBe("第三章格式修复");
  });

  it("清除全部后重开是空的", async () => {
    await createSession({ id: "c1" });
    await appendMessage({ sessionId: "c1", entry: { id: "u1", role: "user", content: "x", createdAt: "" }, seq: 1 });
    await purgeAllSessions();
    await closeSessionStore();

    expect(await listSessions()).toEqual([]);
    expect(await loadMessages("c1")).toEqual([]);
  });
});
