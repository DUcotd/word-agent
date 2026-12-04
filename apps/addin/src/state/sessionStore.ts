/**
 * 会话历史持久化（IndexedDB）。
 *
 * 为什么必须持久化：任务窗格一关，聊天记录就全没了。
 * 用户改到一半去查资料、关掉 Word 再打开，回来面对的是一片空白——
 * 而文档其实已经被改过好几轮了，他却不知道上一轮 AI 说了什么、改了什么。
 * development-plan.md 第 4 节也明确要求"会话管理：新建、重命名、删除、IndexedDB 历史"。
 *
 * 为什么用 IndexedDB 而不是 localStorage：
 * localStorage 只有 5MB 且是同步 API（写大对象会卡住 UI 线程），
 * 而一段长对话的 Markdown 很容易超过几百 KB。IndexedDB 是异步的、配额大得多。
 *
 * 隐私约束（计划 9.2）：只存**对话内容**与文档标识，绝不存：
 * - API Key / Gateway Token / Bridge Token（那些走 sessionStorage 或磁盘 token 文件）
 * - 文档正文快照（正文只存摘要与索引，索引在内存里重建）
 *
 * 提供一键擦除：用户必须能清掉自己留下的所有痕迹。
 */

import { openDB, type IDBPDatabase } from "idb";
import type { ChatEntry } from "../state/store.js";

/** 单条会话。 */
export interface StoredSession {
  id: string;
  title: string;
  createdAt: string;
  updatedAt: string;
  /** 这份会话对应的文档标识（路径或占位 ID），用于把历史按文档分开。 */
  documentId: string | null;
  /** 消息条数，用于列表展示（避免为了显示条数而加载全部消息）。 */
  messageCount: number;
}

/** 一条消息。与 ChatEntry 同构，但去掉流式标记（历史里不会有半截消息）。 */
export interface StoredMessage {
  sessionId: string;
  /** 自增序号，用于保持顺序且允许同一毫秒内多条消息。 */
  seq: number;
  role: "user" | "assistant";
  content: string;
  createdAt: string;
  errorCode?: string;
  errorMessage?: string;
}

const DB_NAME = "word-agent";
/*
 * 版本 2：新增 operationLog。
 *
 * 为什么要持久化操作记录：它是用户事后唯一的回溯依据——
 * 「三天前那次改格式到底改对了没有」只有这里能回答。
 * 而之前它只在内存里，关掉侧栏就没了。
 *
 * 升级用「缺什么建什么」而不是按版本号分支：
 * 用户可能从任意旧版本跳上来，按版本号写 if 很容易漏掉中间某一步。
 */
const DB_VERSION = 2;
const SESSIONS = "sessions";
const MESSAGES = "messages";
const OPERATIONS = "operations";

let dbPromise: Promise<IDBPDatabase> | null = null;

/**
 * 打开数据库。
 *
 * 缓存 Promise 而不是每次 openDB：任务窗格里每次发消息都会读写一次，
 * 反复 open 会有明显的延迟，而且在 WebView2 上并发 open 可能抛 VersionError。
 */
function getDb(): Promise<IDBPDatabase> {
  if (!dbPromise) {
    dbPromise = openDB(DB_NAME, DB_VERSION, {
      upgrade(db) {
        if (!db.objectStoreNames.contains(SESSIONS)) {
          const store = db.createObjectStore(SESSIONS, { keyPath: "id" });
          store.createIndex("updatedAt", "updatedAt");
        }
        if (!db.objectStoreNames.contains(MESSAGES)) {
          const store = db.createObjectStore(MESSAGES, { keyPath: ["sessionId", "seq"] });
          store.createIndex("sessionId", "sessionId");
        }
        if (!db.objectStoreNames.contains(OPERATIONS)) {
          const store = db.createObjectStore(OPERATIONS, { keyPath: ["sessionId", "txId"] });
          store.createIndex("sessionId", "sessionId");
          store.createIndex("startedAt", "startedAt");
        }
      },
    });
  }
  return dbPromise;
}

/** 存储不可用时（隐私模式、配额耗尽）静默降级为"本次会话有效"。 */
function isUnavailableError(error: unknown): boolean {
  const name = (error as { name?: string })?.name ?? "";
  return name === "SecurityError" || name === "QuotaExceededError" || name === "InvalidStateError";
}

/**
 * 新建会话。
 *
 * 标题默认取第一条用户消息的前 30 字：让用户在列表里认得出这是哪次对话，
 * 而不是面对一排"新会话 1 / 新会话 2"。用户重命名后就不再自动覆盖。
 */
export async function createSession(input: { id: string; title?: string; documentId?: string | null; now?: string }): Promise<StoredSession> {
  const now = input.now ?? new Date().toISOString();
  const session: StoredSession = {
    id: input.id,
    title: input.title ?? "新会话",
    createdAt: now,
    updatedAt: now,
    documentId: input.documentId ?? null,
    messageCount: 0,
  };
  try {
    const db = await getDb();
    await db.put(SESSIONS, session);
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
  }
  return session;
}

/** 列出全部会话，最近更新的在前。 */
export async function listSessions(): Promise<StoredSession[]> {
  try {
    const db = await getDb();
    const all = (await db.getAll(SESSIONS)) as StoredSession[];
    return all.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  } catch (error) {
    if (isUnavailableError(error)) return [];
    throw error;
  }
}

export async function getSession(id: string): Promise<StoredSession | null> {
  try {
    const db = await getDb();
    return ((await db.get(SESSIONS, id)) as StoredSession | undefined) ?? null;
  } catch (error) {
    if (isUnavailableError(error)) return null;
    throw error;
  }
}

/**
 * 追加一条消息。
 *
 * 同时更新会话的 updatedAt 与 messageCount：
 * 列表要按最近更新排序，而每次排序前重新数一遍消息是 O(n) 的浪费。
 */
export async function appendMessage(input: {
  sessionId: string;
  entry: ChatEntry;
  seq: number;
  now?: string;
}): Promise<void> {
  const now = input.now ?? new Date().toISOString();
  const message: StoredMessage = {
    sessionId: input.sessionId,
    seq: input.seq,
    role: input.entry.role,
    content: input.entry.content,
    createdAt: input.entry.createdAt || now,
    ...(input.entry.error ? { errorCode: input.entry.error.code, errorMessage: input.entry.error.message } : {}),
  };
  try {
    const db = await getDb();
    const tx = db.transaction([MESSAGES, SESSIONS], "readwrite");
    await tx.objectStore(MESSAGES).put(message);
    const session = (await tx.objectStore(SESSIONS).get(input.sessionId)) as StoredSession | undefined;
    if (session) {
      await tx.objectStore(SESSIONS).put({
        ...session,
        updatedAt: now,
        messageCount: session.messageCount + 1,
        // 第一条用户消息决定标题（用户已重命名过的不覆盖）。
        ...(session.title === "新会话" && input.entry.role === "user"
          ? { title: input.entry.content.trim().slice(0, 30) || "新会话" }
          : {}),
      });
    }
    await tx.done;
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
  }
}

/** 读取一份会话的全部消息，按 seq 升序。 */
export async function loadMessages(sessionId: string): Promise<StoredMessage[]> {
  try {
    const db = await getDb();
    const rows = (await db.getAllFromIndex(MESSAGES, "sessionId", sessionId)) as StoredMessage[];
    return rows.sort((a, b) => a.seq - b.seq);
  } catch (error) {
    if (isUnavailableError(error)) return [];
    throw error;
  }
}

/** 重命名。空标题直接忽略——允许空标题会让列表出现无法点击的空行。 */
export async function renameSession(id: string, title: string, now = new Date().toISOString()): Promise<void> {
  const trimmed = title.trim();
  if (trimmed.length === 0) return;
  try {
    const db = await getDb();
    const session = (await db.get(SESSIONS, id)) as StoredSession | undefined;
    if (!session) return;
    await db.put(SESSIONS, { ...session, title: trimmed.slice(0, 80), updatedAt: now });
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
  }
}

/**
 * 删除一份会话及其全部消息。
 *
 * 必须在一个事务里删两张表：只删会话会留下孤儿消息，
 * 越积越多且用户永远看不到（也就永远删不掉）。
 */
export async function deleteSession(id: string): Promise<void> {
  try {
    const db = await getDb();
    /*
     * 操作记录也必须一起删。
     *
     * 它包含文档改动历史与校验结论——会话删了记录还留着，
     * 既违背"删除"的语义，也违背隐私承诺（用户以为删干净了）。
     */
    const tx = db.transaction([MESSAGES, SESSIONS, OPERATIONS], "readwrite");
    const keys = await tx.objectStore(MESSAGES).index("sessionId").getAllKeys(id);
    for (const key of keys) await tx.objectStore(MESSAGES).delete(key);
    const opKeys = await tx.objectStore(OPERATIONS).index("sessionId").getAllKeys(id);
    for (const key of opKeys) await tx.objectStore(OPERATIONS).delete(key);
    await tx.objectStore(SESSIONS).delete(id);
    await tx.done;
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
  }
}

/**
 * 一键擦除全部历史（计划 9.2「用户可清除历史」）。
 *
 * 直接删库而不是逐条删：逐条删在大库上要几秒，而用户点"清除"时期待的是立即生效。
 * 删库后把缓存的 Promise 清掉，下次写入会重新建库。
 */
export async function purgeAllSessions(): Promise<void> {
  try {
    const db = await getDb();
    const tx = db.transaction([MESSAGES, SESSIONS, OPERATIONS], "readwrite");
    await tx.objectStore(MESSAGES).clear();
    await tx.objectStore(SESSIONS).clear();
    // 「清除全部」必须真的清干净：操作记录里也有文档改动痕迹。
    await tx.objectStore(OPERATIONS).clear();
    await tx.done;
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
  }
}


/** 一条持久化的操作记录。 */
export interface StoredOperation {
  sessionId: string;
  txId: string;
  planId: string;
  status: string;
  startedAt: string;
  finishedAt?: string;
  operationCount: number;
  undoSteps?: number;
  snapshotId?: string | null;
  /** 这次执行发生在哪份文档上、当时的文档版本（撤销前必须核对）。 */
  documentId?: string | null;
  documentVersion?: string | null;
  /** 这份快照属于哪份文档（跨文档恢复时必须核对）。 */
  snapshotDocumentId?: string | null;
  /** 「成功了但你需要知道」的逐条提示。 */
  warnings?: string[];
  /** 读回校验是否通过；未做校验时缺省。 */
  verificationPassed?: boolean;
  /**
   * 这次执行改了一部分就失败了。
   *
   * 必须落库：失败消息只在执行那一刻可见，而"文档里到底动过没有"
   * 是用户事后最需要知道的。把部分写入当成"什么都没发生"，
   * 用户会认为不需要检查文档——而实际上有几段已经被改了。
   */
  partialWrite?: boolean;
  /** 有写入结果未知（写进去了但没通过读回校验）。 */
  writeUncertain?: boolean;
  /** 实际改动过的锚点（只存锚点，不存正文）。 */
  changedTargets?: string[];
}

/**
 * 记一条操作记录。
 *
 * 为什么必须落库：操作记录是用户事后唯一的回溯依据——
 * 「三天前那次改格式到底改对了没有」只有这里能回答。
 * 之前它只在内存里，关掉侧栏就没了。
 */
export async function appendOperation(input: {
  sessionId: string;
  operation: Omit<StoredOperation, "sessionId">;
}): Promise<void> {
  try {
    const db = await getDb();
    await db.put(OPERATIONS, { ...input.operation, sessionId: input.sessionId });
  } catch (error) {
    // 存储不可用时静默降级：记录丢了不该让用户以为这次修改失败了。
    if (!isUnavailableError(error)) throw error;
  }
}

/** 读一份会话的操作记录，按开始时间倒序（最近的在前）。 */
export async function loadOperations(sessionId: string): Promise<StoredOperation[]> {
  try {
    const db = await getDb();
    const rows = await db.getAllFromIndex(OPERATIONS, "sessionId", sessionId);
    return rows.sort((a, b) => b.startedAt.localeCompare(a.startedAt));
  } catch (error) {
    if (!isUnavailableError(error)) throw error;
    return [];
  }
}
/** 测试用：关闭并丢弃缓存的连接。 */
export async function closeSessionStore(): Promise<void> {
  if (!dbPromise) return;
  try {
    (await dbPromise).close();
  } catch {
    // 已经关闭或从未成功打开。
  }
  dbPromise = null;
}
