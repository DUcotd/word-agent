import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { MemoryStore } from "./store.js";
import type { Embedder, MemoryEntry } from "./types.js";

/** 确定性假 embedder：把文本映射到固定维度，语义相近的词共享分量。 */
class FakeEmbedder implements Embedder {
  calls = 0;
  async embed(text: string): Promise<number[]> {
    this.calls += 1;
    const lower = text.toLowerCase();
    return [
      lower.includes("引用") || lower.includes("citation") ? 1 : 0,
      lower.includes("表格") || lower.includes("table") ? 1 : 0,
      lower.includes("排版") || lower.includes("layout") ? 1 : 0,
      0.1,
    ];
  }
}

/** 永远抛错的 embedder：验证"向量失败退化为关键词"的路径。 */
class BrokenEmbedder implements Embedder {
  async embed(): Promise<number[]> {
    throw new Error("模型不可用");
  }
}

let dir: string;
let store: MemoryStore;

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), "memory-store-"));
});

afterEach(async () => {
  store?.close();
  await rm(dir, { recursive: true, force: true });
});

function open(opts: { embedder?: Embedder } = {}): MemoryStore {
  store = new MemoryStore({ dir, ...(opts.embedder !== undefined ? { embedder: opts.embedder } : {}) });
  return store;
}

describe("MemoryStore.add", () => {
  it("写入并返回完整条目", async () => {
    const s = open();
    const entry = await s.add({ scope: "global", kind: "preference", text: "  用户偏好中文标题  " });
    expect(entry.id.length).toBeGreaterThan(0);
    expect(entry.text).toBe("用户偏好中文标题");
    expect(entry.useCount).toBe(0);
    expect(entry.createdAt).toBe(entry.lastUsedAt);
  });

  it("空文本抛 EmptyMemoryText", async () => {
    const s = open();
    await expect(s.add({ scope: "global", kind: "fact", text: "   " })).rejects.toMatchObject({ code: "EmptyMemoryText" });
  });

  it("document 作用域缺少 documentHash 抛错", async () => {
    const s = open();
    await expect(s.add({ scope: "document", kind: "fact", text: "内容" })).rejects.toMatchObject({ code: "MissingDocumentHash" });
  });

  it("有 embedder 时写入向量", async () => {
    const s = open({ embedder: new FakeEmbedder() });
    const entry = await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    expect(entry.embedding).toEqual([1, 0, 0, 0.1]);
  });

  it("embedder 抛错时仍然写入（无向量）", async () => {
    const s = open({ embedder: new BrokenEmbedder() });
    const entry = await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    expect(entry.embedding).toBeUndefined();
  });

  it("注入的 idFactory 与时钟生效", async () => {
    const fixed = new Date("2026-01-02T03:04:05.000Z");
    store = new MemoryStore({ dir, idFactory: () => "fixed-id", now: () => fixed });
    const entry = await store.add({ scope: "global", kind: "fact", text: "内容" });
    expect(entry.id).toBe("fixed-id");
    expect(entry.createdAt).toBe(fixed.toISOString());
  });
});

describe("MemoryStore.search 关键词路径", () => {
  it("命中相关条目", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "preference", text: "标题使用中文编号" });
    await s.add({ scope: "global", kind: "fact", text: "表格首行加粗" });
    const hits = await s.search("中文编号");
    expect(hits).toHaveLength(1);
    expect(hits[0]?.text).toBe("标题使用中文编号");
  });

  it("命中后 useCount 与 lastUsedAt 递增", async () => {
    let tick = 0;
    store = new MemoryStore({ dir, now: () => new Date(2026, 0, 1, 0, 0, tick++) });
    const entry = await store.add({ scope: "global", kind: "fact", text: "引用上标" });
    const hits = await store.search("引用上标");
    expect(hits[0]?.useCount).toBe(1);
    expect(hits[0]?.lastUsedAt).not.toBe(entry.lastUsedAt);
    const again = await store.search("引用上标");
    expect(again[0]?.useCount).toBe(2);
  });

  it("低于 minScore 不返回", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用上标" });
    expect(await s.search("完全无关的内容")).toEqual([]);
  });

  it("limit 生效", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式 一" });
    await s.add({ scope: "global", kind: "fact", text: "引用格式 二" });
    await s.add({ scope: "global", kind: "fact", text: "引用格式 三" });
    expect(await s.search("引用格式", { limit: 2 })).toHaveLength(2);
    expect(await s.search("引用格式", { limit: 0 })).toEqual([]);
  });

  it("空查询返回空数组", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用" });
    expect(await s.search("   ")).toEqual([]);
  });

  it("空库返回空数组", async () => {
    const s = open();
    expect(await s.search("引用")).toEqual([]);
  });

  it("scope 过滤生效", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    await s.add({ scope: "session", kind: "fact", text: "引用格式" });
    const hits = await s.search("引用格式", { scope: "session" });
    expect(hits).toHaveLength(1);
    expect(hits[0]?.scope).toBe("session");
  });

  it("documentHash 过滤：只排除其他文档的 document 记忆", async () => {
    const s = open();
    await s.add({ scope: "document", documentHash: "hash-a", kind: "fact", text: "引用格式 A" });
    await s.add({ scope: "document", documentHash: "hash-b", kind: "fact", text: "引用格式 B" });
    await s.add({ scope: "global", kind: "fact", text: "引用格式 全局" });
    const hits = await s.search("引用格式", { documentHash: "hash-a" });
    expect(hits.map((h) => h.text).sort()).toEqual(["引用格式 A", "引用格式 全局"]);
  });

  it("correction 优先于同分 fact", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用用方括号" });
    await s.add({ scope: "global", kind: "correction", text: "引用用方括号" });
    const hits = await s.search("引用用方括号");
    expect(hits[0]?.kind).toBe("correction");
  });
});

describe("MemoryStore.search 向量路径", () => {
  it("有 embedder 时用余弦相似度", async () => {
    const s = open({ embedder: new FakeEmbedder() });
    await s.add({ scope: "global", kind: "fact", text: "citation 格式" });
    await s.add({ scope: "global", kind: "fact", text: "table 布局" });
    const hits = await s.search("引用 citation");
    expect(hits[0]?.text).toBe("citation 格式");
  });

  it("查询向量化失败时退化为关键词", async () => {
    const embedder = new FakeEmbedder();
    const s = open({ embedder });
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    embedder.embed = async () => {
      throw new Error("挂了");
    };
    const hits = await s.search("引用格式");
    expect(hits).toHaveLength(1);
  });

  it("无向量的旧条目走关键词路径", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    const withEmbedder = new MemoryStore({ dir, embedder: new FakeEmbedder() });
    try {
      const hits = await withEmbedder.search("引用格式");
      expect(hits).toHaveLength(1);
    } finally {
      withEmbedder.close();
    }
  });
});

describe("MemoryStore.forget / purge", () => {
  it("forget 删除后不可检索", async () => {
    const s = open();
    const entry = await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    expect(await s.search("引用格式")).toHaveLength(1);
    expect(await s.forget(entry.id)).toBe(true);
    expect(await s.search("引用格式")).toEqual([]);
  });

  it("forget 不存在的 id 返回 false", async () => {
    const s = open();
    expect(await s.forget("nope")).toBe(false);
  });

  it("purgeDocument 只删该文档的 document 记忆", async () => {
    const s = open();
    await s.add({ scope: "document", documentHash: "hash-a", kind: "fact", text: "引用格式 A" });
    await s.add({ scope: "document", documentHash: "hash-b", kind: "fact", text: "引用格式 B" });
    await s.add({ scope: "global", kind: "fact", text: "引用格式 全局" });
    expect(await s.purgeDocument("hash-a")).toBe(1);
    const remaining = await s.search("引用格式");
    expect(remaining.map((h) => h.text).sort()).toEqual(["引用格式 B", "引用格式 全局"]);
  });

  it("purgeDocument 空哈希返回 0", async () => {
    const s = open();
    expect(await s.purgeDocument("")).toBe(0);
  });

  it("purgeAll 清除后不可检索", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    await s.add({ scope: "session", kind: "preference", text: "引用格式 偏好" });
    expect(await s.purgeAll()).toBe(2);
    expect(await s.search("引用格式")).toEqual([]);
    expect(await s.stats()).toEqual({ total: 0, byScope: {} });
  });

  it("purgeAll 后重新打开数据库仍然为空（真实落盘）", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    await s.purgeAll();
    s.close();
    store = new MemoryStore({ dir });
    expect(await store.search("引用格式")).toEqual([]);
    expect((await store.stats()).total).toBe(0);
  });
});

describe("MemoryStore.stats", () => {
  it("按作用域统计", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "a" });
    await s.add({ scope: "global", kind: "fact", text: "b" });
    await s.add({ scope: "session", kind: "fact", text: "c" });
    await s.add({ scope: "document", documentHash: "h", kind: "fact", text: "d" });
    expect(await s.stats()).toEqual({ total: 4, byScope: { global: 2, session: 1, document: 1 } });
  });
});

describe("MemoryStore 持久化", () => {
  it("重新打开数据库后条目仍在", async () => {
    const s = open();
    const entry = await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    s.close();
    store = new MemoryStore({ dir });
    const hits = await store.search("引用格式");
    expect(hits[0]?.id).toBe(entry.id);
  });

  it("损坏的 embedding 文本退化为无向量而不抛错", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    s.close();
    // 直接改坏数据库里的 embedding 列，模拟旧版本/半截写入。
    const Database = (await import("better-sqlite3")).default;
    const raw = new Database(join(dir, "memory.sqlite"));
    raw.prepare("UPDATE memory_entries SET embedding = ?").run("{not-json");
    raw.close();
    store = new MemoryStore({ dir, embedder: new FakeEmbedder() });
    const hits = await store.search("引用格式");
    expect(hits).toHaveLength(1);
  });

  it("embedding 是非法 JSON 数组时也被忽略", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    s.close();
    const Database = (await import("better-sqlite3")).default;
    const raw = new Database(join(dir, "memory.sqlite"));
    raw.prepare("UPDATE memory_entries SET embedding = ?").run(JSON.stringify(["a", "b"]));
    raw.close();
    store = new MemoryStore({ dir });
    const hits = await store.search("引用格式");
    expect(hits).toHaveLength(1);
    expect(hits[0]?.embedding).toBeUndefined();
  });

  it("embedding 为空字符串时视为无向量", async () => {
    const s = open();
    await s.add({ scope: "global", kind: "fact", text: "引用格式" });
    s.close();
    const Database = (await import("better-sqlite3")).default;
    const raw = new Database(join(dir, "memory.sqlite"));
    raw.prepare("UPDATE memory_entries SET embedding = ?").run("");
    raw.close();
    store = new MemoryStore({ dir });
    const hits: MemoryEntry[] = await store.search("引用格式");
    expect(hits).toHaveLength(1);
  });
});
