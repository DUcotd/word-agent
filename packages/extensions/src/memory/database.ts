/**
 * SQLite 打开与建表。
 *
 * 为什么用 better-sqlite3 而不是自己写 JSON 文件：
 * 记忆需要"按文档哈希批量删除"与"按作用域统计"，JSON 全量重写在条目多时
 * 会变成 O(n) 的写放大，而且进程崩溃时半截文件会让全部记忆不可读。
 * better-sqlite3 是同步 API，写入即持久，且带事务。
 *
 * 若原生模块在某些环境装不上，调用方会收到明确错误（见 openMemoryDatabase 的 throw），
 * 而不是静默退化成"记忆不生效"。
 */
import Database from "better-sqlite3";
import { mkdirSync } from "node:fs";
import { join } from "node:path";
import type { MemoryEntry } from "./types.js";

export type MemoryDatabase = Database.Database;

/** 建表语句。embedding 存 JSON 文本：SQLite 没有向量类型，数组序列化最直白。 */
const SCHEMA = `
CREATE TABLE IF NOT EXISTS memory_entries (
  id TEXT PRIMARY KEY,
  scope TEXT NOT NULL,
  document_hash TEXT,
  kind TEXT NOT NULL,
  text TEXT NOT NULL,
  embedding TEXT,
  created_at TEXT NOT NULL,
  last_used_at TEXT NOT NULL,
  use_count INTEGER NOT NULL DEFAULT 0
);
CREATE INDEX IF NOT EXISTS idx_memory_scope ON memory_entries(scope);
CREATE INDEX IF NOT EXISTS idx_memory_document ON memory_entries(document_hash);
`;

/**
 * 打开（并初始化）记忆数据库。目录不存在时创建。
 *
 * 使用 WAL：读写并发时不互相阻塞，且崩溃后恢复更快。
 */
export function openMemoryDatabase(dir: string): MemoryDatabase {
  mkdirSync(dir, { recursive: true });
  const file = join(dir, "memory.sqlite");
  const db = new Database(file);
  db.pragma("journal_mode = WAL");
  db.exec(SCHEMA);
  return db;
}

/** 数据库行的形状（snake_case，与 SQL 列名一一对应）。 */
export interface MemoryRow {
  id: string;
  scope: string;
  document_hash: string | null;
  kind: string;
  text: string;
  embedding: string | null;
  created_at: string;
  last_used_at: string;
  use_count: number;
}

/**
 * 行 → MemoryEntry。
 *
 * embedding 解析失败时当作"没有向量"而不是抛错：一条坏数据不该让
 * 整个记忆库无法检索；退化成关键词匹配仍然能给出有用结果。
 */
export function rowToEntry(row: MemoryRow): MemoryEntry {
  let embedding: number[] | undefined;
  if (row.embedding !== null && row.embedding.length > 0) {
    try {
      const parsed: unknown = JSON.parse(row.embedding);
      if (Array.isArray(parsed) && parsed.every((v) => typeof v === "number")) {
        embedding = parsed as number[];
      }
    } catch {
      embedding = undefined;
    }
  }
  return {
    id: row.id,
    scope: row.scope as MemoryEntry["scope"],
    ...(row.document_hash !== null ? { documentHash: row.document_hash } : {}),
    kind: row.kind as MemoryEntry["kind"],
    text: row.text,
    ...(embedding !== undefined ? { embedding } : {}),
    createdAt: row.created_at,
    lastUsedAt: row.last_used_at,
    useCount: row.use_count,
  };
}
