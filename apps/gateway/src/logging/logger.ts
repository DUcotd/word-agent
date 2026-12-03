/**
 * 结构化 JSONL 日志（计划 4.13 / 9.2）。
 *
 * 脱敏是本模块的**唯一职责边界**：调用方只能传结构化字段，正文、密钥、Authorization
 * 头必须在这里被剔除；即使调用方误传，也要在落盘前被 redact 掉。
 */

import { appendFile, mkdir } from "node:fs/promises";
import { join } from "node:path";

/** 日志级别；debug 仅用于本地排障，不记录正文。 */
export type LogLevel = "debug" | "info" | "warn" | "error";

/** 日志中允许出现的字段。字段白名单优于黑名单：新增字段必须显式声明，避免误传正文。 */
export interface LogFields {
  module?: string;
  event?: string;
  requestId?: string;
  providerId?: string;
  model?: string;
  route?: string;
  method?: string;
  statusCode?: number;
  durationMs?: number;
  messageCount?: number;
  messageChars?: number;
  tokenCount?: number;
  toolCount?: number;
  streamEvents?: number;
  errorCode?: string;
  retryable?: boolean;
  [key: string]: unknown;
}

export interface LogRecord extends LogFields {
  ts: string;
  level: LogLevel;
  msg: string;
}

/** 任何情况下都不允许落盘的键（大小写不敏感，含嵌套）。 */
const FORBIDDEN_KEYS: readonly string[] = [
  "authorization",
  "apikey",
  "api_key",
  "key",
  "secret",
  "secrets",
  "token",
  "x-wai-token",
  "password",
  "messages",
  "content",
  "prompt",
  "completion",
  "text",
  "body",
  "rawbody",
  "headers",
  "cookie",
];

const REDACTED = "[redacted]";
const MAX_DEPTH = 4;
const MAX_STRING = 512;

/**
 * 明文密钥的形态特征。字段白名单挡不住"把密钥写进 msg 字符串"这类误用，
 * 所以对最终落盘的每个字符串再做一次内容扫描：宁可多打码，也不能让密钥进日志。
 */
const SECRET_PATTERNS: readonly RegExp[] = [
  /\bsk-[A-Za-z0-9_-]{8,}/g,
  /\bBearer\s+[A-Za-z0-9._~+/=-]{8,}/gi,
  /\bx-wai-token\b\s*[:=]\s*\S+/gi,
  /\b(api[_-]?key|token|secret|password)\b\s*[:=]\s*\S+/gi,
];

/** 截断 + 打码：msg 与普通字符串字段共用同一条路径，避免两套规则走样。 */
function sanitizeString(value: string): string {
  let text = value;
  for (const pattern of SECRET_PATTERNS) {
    text = text.replace(pattern, REDACTED);
  }
  return text.length <= MAX_STRING ? text : `${text.slice(0, MAX_STRING)}…`;
}

function isForbiddenKey(key: string): boolean {
  const normalized = key.toLowerCase().replace(/[^a-z0-9_-]/g, "");
  return FORBIDDEN_KEYS.includes(normalized);
}

/**
 * 递归脱敏：命中禁用键直接替换为 [redacted]；数组与对象限深，避免异常结构导致日志爆炸。
 * 字符串统一走 sanitizeString：截断防正文 + 打码防密钥，两道都做而不是二选一。
 */
export function redact(value: unknown, depth = 0): unknown {
  if (value === null || value === undefined) return value;
  if (typeof value === "string") {
    return sanitizeString(value);
  }
  if (typeof value === "number" || typeof value === "boolean") return value;
  if (depth >= MAX_DEPTH) return "[depth-limit]";
  if (Array.isArray(value)) {
    return value.slice(0, 50).map((item) => redact(item, depth + 1));
  }
  if (value instanceof Error) {
    // 异常 message 常来自上游响应体，同样要过打码与截断。
    return { name: value.name, message: sanitizeString(value.message) };
  }
  if (typeof value === "object") {
    const out: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value as Record<string, unknown>)) {
      out[key] = isForbiddenKey(key) ? REDACTED : redact(item, depth + 1);
    }
    return out;
  }
  return String(value);
}

export interface LoggerOptions {
  /** 日志目录；为 null 时只写内存（测试用）。 */
  dir: string | null;
  /** 文件名前缀，按天切分。 */
  filePrefix?: string;
  /** 是否同时输出到 stdout。 */
  toConsole?: boolean;
  /** 时间源，测试注入固定时钟。 */
  now?: () => Date;
}

/**
 * 异步追加式 JSONL 日志器。
 * 选择 appendFile 而不是常驻写流：Gateway 请求量小，避免句柄泄漏与崩溃时丢尾部。
 */
export class Logger {
  private readonly dir: string | null;
  private readonly filePrefix: string;
  private readonly toConsole: boolean;
  private readonly now: () => Date;
  private readonly memory: LogRecord[] = [];
  private writeChain: Promise<void> = Promise.resolve();
  private lastError: string | null = null;

  constructor(options: LoggerOptions) {
    this.dir = options.dir;
    this.filePrefix = options.filePrefix ?? "gateway";
    this.toConsole = options.toConsole ?? false;
    this.now = options.now ?? (() => new Date());
  }

  /** 记录一条日志。永不抛异常：日志失败不能影响请求处理。 */
  log(level: LogLevel, msg: string, fields: LogFields = {}): LogRecord {
    const record: LogRecord = {
      ts: this.now().toISOString(),
      level,
      // msg 也过一遍 sanitizeString：调用方常把异常 message 直接拼进来，
      // 而上游错误体里可能带着明文密钥。
      msg: sanitizeString(msg),
      ...(redact(fields) as LogFields),
    };
    this.memory.push(record);
    if (this.memory.length > 500) this.memory.shift();
    if (this.toConsole) {
      // eslint-disable-next-line no-console
      console.log(JSON.stringify(record));
    }
    if (this.dir) {
      const line = `${JSON.stringify(record)}\n`;
      const target = join(this.dir, `${this.filePrefix}-${record.ts.slice(0, 10)}.jsonl`);
      this.writeChain = this.writeChain
        .then(async () => {
          await mkdir(this.dir as string, { recursive: true });
          await appendFile(target, line, "utf8");
        })
        .catch((error: unknown) => {
          // 写盘失败原因可能带完整路径，但不会有正文/密钥；仍走同一打码规则以防万一。
          this.lastError = sanitizeString((error as Error).message);
        });
    }
    return record;
  }

  debug(msg: string, fields?: LogFields): LogRecord {
    return this.log("debug", msg, fields);
  }

  info(msg: string, fields?: LogFields): LogRecord {
    return this.log("info", msg, fields);
  }

  warn(msg: string, fields?: LogFields): LogRecord {
    return this.log("warn", msg, fields);
  }

  error(msg: string, fields?: LogFields): LogRecord {
    return this.log("error", msg, fields);
  }

  /** 等待所有排队写入落盘；进程退出与测试断言前必须调用。 */
  async flush(): Promise<void> {
    await this.writeChain;
  }

  /** 最近的内存日志（受 500 条上限约束），用于测试与 /health 排障。 */
  recent(limit = 50): LogRecord[] {
    return this.memory.slice(-limit);
  }

  /** 最近一次写盘失败原因；null 表示正常。 */
  get writeError(): string | null {
    return this.lastError;
  }
}
