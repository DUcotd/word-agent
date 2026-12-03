/**
 * 会话持久化（JSONL，追加写）。
 *
 * 为什么用 JSONL 而不是 SQLite：会话是"整条覆盖"语义，追加写 + 启动时回放足以保证崩溃安全，
 * 且不需要引入原生模块；行数过多时自动压缩，避免文件无限增长。
 */

import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { randomBytes } from "node:crypto";
import type { ChatMessage } from "@word-agent/protocol";

/** 一条会话记录；messages 是完整对话，便于加载项恢复上下文。 */
export interface ChatSession {
  sessionId: string;
  title: string;
  createdAt: string;
  updatedAt: string;
  providerId: string | null;
  model: string | null;
  messages: ChatMessage[];
}

/** 列表视图：不带 messages，避免一次拉取全部历史正文。 */
export interface ChatSessionSummary {
  sessionId: string;
  title: string;
  createdAt: string;
  updatedAt: string;
  messageCount: number;
}

interface SessionLine {
  op: "upsert" | "delete";
  sessionId: string;
  at: string;
  session?: ChatSession;
}

export interface SessionStoreOptions {
  now?: () => Date;
  /** 超过该行数后压缩文件；默认 500。 */
  compactAfterLines?: number;
}

export class SessionStore {
  private readonly filePath: string;
  private readonly now: () => Date;
  private readonly compactAfterLines: number;
  private sessions: Map<string, ChatSession> | null = null;
  private lineCount = 0;
  private writeChain: Promise<void> = Promise.resolve();

  constructor(filePath: string, options: SessionStoreOptions = {}) {
    this.filePath = filePath;
    this.now = options.now ?? (() => new Date());
    this.compactAfterLines = options.compactAfterLines ?? 500;
  }

  /** 列出会话摘要，按 updatedAt 倒序。 */
  async list(limit = 50): Promise<ChatSessionSummary[]> {
    const sessions = await this.load();
    return [...sessions.values()]
      .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt))
      .slice(0, Math.max(1, limit))
      .map((session) => ({
        sessionId: session.sessionId,
        title: session.title,
        createdAt: session.createdAt,
        updatedAt: session.updatedAt,
        messageCount: session.messages.length,
      }));
  }

  /** 读取完整会话；不存在返回 null。 */
  async get(sessionId: string): Promise<ChatSession | null> {
    const sessions = await this.load();
    const found = sessions.get(sessionId);
    return found ? cloneSession(found) : null;
  }

  /** 覆盖式写入（新增或更新）。 */
  async put(input: {
    sessionId: string;
    title?: string;
    providerId?: string | null;
    model?: string | null;
    messages: ChatMessage[];
  }): Promise<ChatSession> {
    const sessions = await this.load();
    const timestamp = this.now().toISOString();
    const existing = sessions.get(input.sessionId);
    const record: ChatSession = {
      sessionId: input.sessionId,
      title: input.title ?? existing?.title ?? defaultTitle(input.messages),
      createdAt: existing?.createdAt ?? timestamp,
      updatedAt: timestamp,
      providerId: input.providerId ?? existing?.providerId ?? null,
      model: input.model ?? existing?.model ?? null,
      messages: input.messages.map((message) => ({ ...message })),
    };
    sessions.set(record.sessionId, record);
    await this.append({ op: "upsert", sessionId: record.sessionId, at: timestamp, session: record });
    return cloneSession(record);
  }

  /** 删除会话；返回是否命中。 */
  async remove(sessionId: string): Promise<boolean> {
    const sessions = await this.load();
    if (!sessions.delete(sessionId)) return false;
    await this.append({ op: "delete", sessionId, at: this.now().toISOString() });
    return true;
  }

  private async load(): Promise<Map<string, ChatSession>> {
    if (this.sessions) return this.sessions;
    const sessions = new Map<string, ChatSession>();
    let lines = 0;
    try {
      const raw = await readFile(this.filePath, "utf8");
      for (const line of raw.split("\n")) {
        if (line.trim().length === 0) continue;
        lines += 1;
        let parsed: SessionLine;
        try {
          parsed = JSON.parse(line) as SessionLine;
        } catch {
          // 崩溃可能留下半行：跳过而不是整体失败。
          continue;
        }
        if (parsed.op === "upsert" && parsed.session) {
          sessions.set(parsed.sessionId, parsed.session);
        } else if (parsed.op === "delete") {
          sessions.delete(parsed.sessionId);
        }
      }
    } catch {
      // 文件不存在：空库
    }
    this.lineCount = lines;
    this.sessions = sessions;
    return sessions;
  }

  private async append(line: SessionLine): Promise<void> {
    this.lineCount += 1;
    const payload = `${JSON.stringify(line)}\n`;
    const shouldCompact = this.lineCount > this.compactAfterLines;
    this.writeChain = this.writeChain.then(async () => {
      await mkdir(dirname(this.filePath), { recursive: true });
      if (shouldCompact) {
        await this.compact();
        return;
      }
      const { appendFile } = await import("node:fs/promises");
      await appendFile(this.filePath, payload, "utf8");
    });
    await this.writeChain;
  }

  /** 重写整个文件为当前状态；用临时文件 + rename 保证原子性。 */
  private async compact(): Promise<void> {
    const sessions = this.sessions ?? new Map<string, ChatSession>();
    const lines = [...sessions.values()].map((session) =>
      JSON.stringify({ op: "upsert", sessionId: session.sessionId, at: session.updatedAt, session }),
    );
    const tmp = `${this.filePath}.${randomBytes(4).toString("hex")}.tmp`;
    await writeFile(tmp, lines.length > 0 ? `${lines.join("\n")}\n` : "", "utf8");
    await rename(tmp, this.filePath);
    this.lineCount = lines.length;
  }
}

function cloneSession(session: ChatSession): ChatSession {
  return { ...session, messages: session.messages.map((message) => ({ ...message })) };
}

/** 用首条用户消息生成标题；截断避免标题过长污染列表。 */
function defaultTitle(messages: ChatMessage[]): string {
  const first = messages.find((message) => message.role === "user");
  const text = typeof first?.content === "string" ? first.content : "";
  const normalized = text.replace(/\s+/g, " ").trim();
  if (normalized.length === 0) return "未命名会话";
  return normalized.length <= 40 ? normalized : `${normalized.slice(0, 40)}…`;
}
