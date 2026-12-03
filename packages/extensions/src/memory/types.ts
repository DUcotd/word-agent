/**
 * 记忆条目的类型定义。
 *
 * 为什么 scope 有三档而不是只有 global：文档级记忆（"这一章的术语表用英文缩写"）
 * 在换文档后就是**错误**信息。把它和会话级、全局级混在一起存，
 * 迟早会把上一份文档的偏好应用到下一份文档上。
 */

export type MemoryScope = "document" | "session" | "global";

/** fact=客观事实；preference=用户偏好；correction=用户纠正（权重最高，优先保留）。 */
export type MemoryKind = "fact" | "preference" | "correction";

export interface MemoryEntry {
  id: string;
  scope: MemoryScope;
  documentHash?: string;
  kind: MemoryKind;
  text: string;
  embedding?: number[];
  createdAt: string;
  lastUsedAt: string;
  useCount: number;
}

/** 向量化接口。没有 embedder 时检索退化为关键词匹配（仍然可用，只是召回率低）。 */
export interface Embedder {
  embed(text: string): Promise<number[]>;
}

export interface MemorySearchOptions {
  scope?: MemoryScope;
  limit?: number;
  /** 只检索某个文档的记忆。document 作用域的条目按此过滤，其他作用域不受影响。 */
  documentHash?: string;
}

export interface MemoryStats {
  total: number;
  byScope: Record<string, number>;
}

export interface MemoryStoreOptions {
  /** 数据目录。SQLite 文件为 <dir>/memory.sqlite。 */
  dir: string;
  embedder?: Embedder;
  /** 注入时钟，便于测试时间相关的行为（purge 的过期策略等）。 */
  now?: () => Date;
  /** 注入 id 生成器。 */
  idFactory?: () => string;
  /** 关键词检索的最低得分，低于它的结果不返回。默认 0.2。 */
  minScore?: number;
}
