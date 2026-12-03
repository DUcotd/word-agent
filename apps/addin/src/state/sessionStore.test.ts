import { describe, expect, it, beforeEach } from "vitest";
import "fake-indexeddb/auto";
import {
  appendMessage,
  closeSessionStore,
  createSession,
  deleteSession,
  getSession,
  listSessions,
  loadMessages,
  purgeAllSessions,
  renameSession,
} from "./sessionStore.js";

/**
 * 会话历史的三条硬约束：
 * 1. 关掉任务窗格再打开，聊天记录还在（这是"持久化"的定义）；
 * 2. 删除会话时孤儿消息必须一起删（否则越积越多且用户永远删不掉）；
 * 3. 一键擦除必须真的清空（计划 9.2 的隐私要求）。
 */

const entry = (role: "user" | "assistant", content: string, createdAt = "2026-12-02T10:00:00.000Z") => ({
  id: `${role}_${Math.random().toString(36).slice(2, 8)}`,
  role,
  content,
  createdAt,
});

beforeEach(async () => {
  await closeSessionStore();
  await purgeAllSessions();
});

describe("会话 CRUD", () => {
  it("新建后能读回", async () => {
    await createSession({ id: "s1", documentId: "C:/thesis.docx" });
    const session = await getSession("s1");
    expect(session?.id).toBe("s1");
    expect(session?.documentId).toBe("C:/thesis.docx");
    expect(session?.messageCount).toBe(0);
  });

  it("列表按最近更新排序", async () => {
    await createSession({ id: "old", now: "2026-12-01T00:00:00.000Z" });
    await createSession({ id: "new", now: "2026-12-02T00:00:00.000Z" });
    const list = await listSessions();
    expect(list.map((s) => s.id)).toEqual(["new", "old"]);
  });

  it("重命名生效，空标题被忽略", async () => {
    await createSession({ id: "s1" });
    await renameSession("s1", "上标修复");
    expect((await getSession("s1"))?.title).toBe("上标修复");

    await renameSession("s1", "   ");
    expect((await getSession("s1"))?.title).toBe("上标修复");
  });

  it("重命名不存在的会话不抛错", async () => {
    await expect(renameSession("nope", "x")).resolves.toBeUndefined();
  });
});

describe("消息持久化", () => {
  it("追加并按 seq 顺序读回", async () => {
    await createSession({ id: "s1" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "把引用设成上标"), seq: 0 });
    await appendMessage({ sessionId: "s1", entry: entry("assistant", "好的，我找到了 5 处"), seq: 1 });

    const messages = await loadMessages("s1");
    expect(messages.map((m) => m.role)).toEqual(["user", "assistant"]);
    expect(messages[1]?.content).toContain("5 处");
  });

  it("第一条用户消息成为标题（让列表里认得出是哪次对话）", async () => {
    await createSession({ id: "s1" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "把正文引用设为上标"), seq: 0 });
    expect((await getSession("s1"))?.title).toBe("把正文引用设为上标");
  });

  it("用户重命名后不再被自动标题覆盖", async () => {
    await createSession({ id: "s1" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "第一条"), seq: 0 });
    await renameSession("s1", "我起的名");
    await appendMessage({ sessionId: "s1", entry: entry("user", "第二条"), seq: 1 });
    expect((await getSession("s1"))?.title).toBe("我起的名");
  });

  it("messageCount 随追加递增", async () => {
    await createSession({ id: "s1" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "a"), seq: 0 });
    await appendMessage({ sessionId: "s1", entry: entry("assistant", "b"), seq: 1 });
    expect((await getSession("s1"))?.messageCount).toBe(2);
  });

  it("错误信息被保留（用户回来能看到上一轮为什么失败）", async () => {
    await createSession({ id: "s1" });
    await appendMessage({
      sessionId: "s1",
      entry: { ...entry("assistant", ""), error: { code: "ClientError", message: "Gateway 不可达" } },
      seq: 0,
    });
    const messages = await loadMessages("s1");
    expect(messages[0]?.errorCode).toBe("ClientError");
    expect(messages[0]?.errorMessage).toBe("Gateway 不可达");
  });

  it("不存在的会话返回空数组", async () => {
    expect(await loadMessages("nope")).toEqual([]);
  });
});

describe("删除与擦除", () => {
  it("删除会话时消息一起删（不留孤儿）", async () => {
    await createSession({ id: "s1" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "a"), seq: 0 });
    await deleteSession("s1");

    expect(await getSession("s1")).toBeNull();
    expect(await loadMessages("s1")).toEqual([]);
  });

  it("删除一份会话不影响其他会话", async () => {
    await createSession({ id: "s1" });
    await createSession({ id: "s2" });
    await appendMessage({ sessionId: "s2", entry: entry("user", "keep"), seq: 0 });
    await deleteSession("s1");

    expect((await listSessions()).map((s) => s.id)).toEqual(["s2"]);
    expect(await loadMessages("s2")).toHaveLength(1);
  });

  it("一键擦除清空全部会话与消息", async () => {
    await createSession({ id: "s1" });
    await createSession({ id: "s2" });
    await appendMessage({ sessionId: "s1", entry: entry("user", "a"), seq: 0 });

    await purgeAllSessions();

    expect(await listSessions()).toEqual([]);
    expect(await loadMessages("s1")).toEqual([]);
  });
});
