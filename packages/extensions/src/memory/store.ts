/**
 * 记忆存储。
 *
 * 设计取舍：
 * - 写入同步落库（better-sqlite3 同步 API），因为"记住这条"是用户显式动作，
 *   异步排队会让用户在崩溃后丢失刚刚确认的记忆。
 * - 检索把候选全部拉到内存再打分：记忆量级是"每人几百条"，
 *   在这个量级下 SQL 里做向量运算没有收益，反而无法复用同一套打分逻辑。
 * - 命中后更新 useCount / lastUsedAt：这是后续"遗忘低价值记忆"策略的唯一依据。
 */
import { randomUUID } from "node:crypto";
import { cosineSimilarity, keywordScore, tokenize } from "../shared/text.js";
import { openMemoryDatabase, rowToEntry, type MemoryDatabase, type MemoryRow } from "./database.js";
import type { Embedder, MemoryEntry, MemoryKind, MemoryScope, MemorySearchOptions, MemoryStats, MemoryStoreOptions } from "./types.js";

/** 作用域过滤：document 作用域必须同时匹配 documentHash，否则会串文档。 */
function matchesScope(entry: MemoryEntry, scope?: MemoryScope, documentHash?: string): boolean {
  if (scope !== undefined && entry.scope !== scope) return false;
  if (documentHash !== undefined && entry.scope === "document" && entry.documentHash !== documentHash) {
    return false;
  }
  return true;
}

/**
 * 记忆权重：纠正 > 偏好 > 事实。
 * 用户明确纠正过的内容如果再被"事实"顶掉，记忆就失去意义。
 */
function kindWeight(kind: MemoryKind): number {
  if (kind === "correction") return 1.15;
  if (kind === "preference") return 1.05;
  return 1;
}

export class MemoryStore {
  private readonly db: MemoryDatabase;
  private readonly embedder: Embedder | undefined;
  private readonly now: () => Date;
  private readonly idFactory: () => string;
  private readonly minScore: number;

  constructor(opts: MemoryStoreOptions) {
    this.db = openMemoryDatabase(opts.dir);
    this.embedder = opts.embedder;
    this.now = opts.now ?? (() => new Date());
    this.idFactory = opts.idFactory ?? (() => randomUUID());
    this.minScore = opts.minScore ?? 0.2;
  }

  /** 新增一条记忆。有 embedder 时同步算出向量（失败则退化为无向量，不阻断写入）。 */
  async add(entry: Omit<MemoryEntry, "id" | "createdAt" | "lastUsedAt" | "useCount">): Promise<MemoryEntry> {
    const text = entry.text.trim();
    if (text.length === 0) {
      throw Object.assign(new Error("记忆内容不能为空"), { code: "EmptyMemoryText" });
    }
    if (entry.scope === "document" && (entry.documentHash ?? "").length === 0) {
      // document 作用域没有哈希就无法在换文档时清理，等于一条永久污染。
      throw Object.assign(new Error("document 作用域的记忆必须提供 documentHash"), { code: "MissingDocumentHash" });
    }

    let embedding = entry.embedding;
    if (embedding === undefined && this.embedder !== undefined) {
      try {
        embedding = await this.embedder.embed(text);
      } catch {
        embedding = undefined;
      }
    }

    const timestamp = this.now().toISOString();
    const record: MemoryEntry = {
      id: this.idFactory(),
      scope: entry.scope,
      ...(entry.documentHash !== undefined ? { documentHash: entry.documentHash } : {}),
      kind: entry.kind,
      text,
      ...(embedding !== undefined ? { embedding } : {}),
      createdAt: timestamp,
      lastUsedAt: timestamp,
      useCount: 0,
    };

    this.db
      .prepare(
        "INSERT INTO memory_entries (id, scope, document_hash, kind, text, embedding, created_at, last_used_at, use_count) " +
          "VALUES (@id, @scope, @documentHash, @kind, @text, @embedding, @createdAt, @lastUsedAt, @useCount)",
      )
      .run({
        id: record.id,
        scope: record.scope,
        documentHash: record.documentHash ?? null,
        kind: record.kind,
        text: record.text,
        embedding: record.embedding === undefined ? null : JSON.stringify(record.embedding),
        createdAt: record.createdAt,
        lastUsedAt: record.lastUsedAt,
        useCount: record.useCount,
      });

    return record;
  }

  /**
   * 检索。
   *
   * 有 embedder 且条目有向量 → 余弦相似度；否则 → 关键词得分。
   * 两条路径共用同一套作用域过滤与 kind 权重，避免"换个检索方式结果集就变了"。
   */
  async search(query: string, opts: MemorySearchOptions = {}): Promise<MemoryEntry[]> {
    const limit = Math.max(0, opts.limit ?? 5);
    if (limit === 0) return [];
    const trimmed = query.trim();
    if (trimmed.length === 0) return [];

    const rows = this.db.prepare("SELECT * FROM memory_entries").all() as MemoryRow[];
    const entries = rows.map(rowToEntry).filter((entry) => matchesScope(entry, opts.scope, opts.documentHash));
    if (entries.length === 0) return [];

    let queryEmbedding: number[] | undefined;
    if (this.embedder !== undefined) {
      try {
        queryEmbedding = await this.embedder.embed(trimmed);
      } catch {
        queryEmbedding = undefined;
      }
    }

    const queryTokens = tokenize(trimmed);
    const scored = entries.map((entry) => {
      let score: number;
      if (queryEmbedding !== undefined && entry.embedding !== undefined) {
        score = cosineSimilarity(queryEmbedding, entry.embedding);
      } else {
        score = keywordScore(queryTokens, entry.text);
      }
      return { entry, score: score * kindWeight(entry.kind) };
    });

    const hits = scored
      .filter((item) => item.score >= this.minScore)
      .sort((a, b) => {
        if (b.score !== a.score) return b.score - a.score;
        return a.entry.createdAt < b.entry.createdAt ? -1 : a.entry.createdAt > b.entry.createdAt ? 1 : 0;
      })
      .slice(0, limit);

    if (hits.length > 0) this.touch(hits.map((hit) => hit.entry.id));
    return hits.map((hit) => ({ ...hit.entry, useCount: hit.entry.useCount + 1, lastUsedAt: this.now().toISOString() }));
  }

  /** 更新命中条目的使用统计。批量放在一个事务里，避免 N 次 fsync。 */
  private touch(ids: readonly string[]): void {
    const timestamp = this.now().toISOString();
    const stmt = this.db.prepare("UPDATE memory_entries SET use_count = use_count + 1, last_used_at = @ts WHERE id = @id");
    const run = this.db.transaction((list: readonly string[]) => {
      for (const id of list) stmt.run({ id, ts: timestamp });
    });
    run(ids);
  }

  /** 删除一条。返回是否真的删掉了（id 不存在返回 false，便于 UI 提示）。 */
  async forget(id: string): Promise<boolean> {
    const info = this.db.prepare("DELETE FROM memory_entries WHERE id = ?").run(id);
    return info.changes > 0;
  }

  /**
   * 文档哈希变化时清理该文档的 document 作用域记忆。
   *
   * 只删 document 作用域：session/global 记忆与具体文档无关，
   * 一起删掉会让用户觉得"换个文档，AI 就把我说过的偏好忘了"。
   */
  async purgeDocument(documentHash: string): Promise<number> {
    if (documentHash.length === 0) return 0;
    const info = this.db.prepare("DELETE FROM memory_entries WHERE scope = 'document' AND document_hash = ?").run(documentHash);
    return info.changes;
  }

  /** 一键清除全部记忆（隐私要求：必须能彻底删干净，包括 WAL）。 */
  async purgeAll(): Promise<number> {
    const info = this.db.prepare("DELETE FROM memory_entries").run();
    this.db.pragma("wal_checkpoint(TRUNCATE)");
    this.db.exec("VACUUM");
    return info.changes;
  }

  async stats(): Promise<MemoryStats> {
    const rows = this.db.prepare("SELECT scope, COUNT(*) AS c FROM memory_entries GROUP BY scope").all() as Array<{ scope: string; c: number }>;
    const byScope: Record<string, number> = {};
    let total = 0;
    for (const row of rows) {
      byScope[row.scope] = row.c;
      total += row.c;
    }
    return { total, byScope };
  }

  /** 关闭数据库句柄。测试与宿主退出时必须调用，否则 Windows 上文件句柄会阻止删除临时目录。 */
  close(): void {
    if (this.db.open) this.db.close();
  }
}
