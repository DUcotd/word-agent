import { describe, expect, it } from "vitest";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { Logger, redact } from "../src/logging/logger.ts";
import { makeTempDir } from "./helpers.ts";

describe("redact", () => {
  it("剔除密钥、Authorization 与正文类字段", () => {
    const output = redact({
      module: "chat",
      apiKey: "sk-secret",
      Authorization: "Bearer sk-secret",
      token: "abc",
      messages: [{ role: "user", content: "机密正文" }],
      content: "机密正文",
      headers: { "x-wai-token": "abc" },
    }) as Record<string, unknown>;
    expect(output.apiKey).toBe("[redacted]");
    expect(output.Authorization).toBe("[redacted]");
    expect(output.token).toBe("[redacted]");
    expect(output.messages).toBe("[redacted]");
    expect(output.content).toBe("[redacted]");
    expect(output.headers).toBe("[redacted]");
    expect(output.module).toBe("chat");
  });

  it("保留普通数值与短字符串", () => {
    const output = redact({ durationMs: 12, providerId: "openai", ok: true }) as Record<string, unknown>;
    expect(output).toEqual({ durationMs: 12, providerId: "openai", ok: true });
  });

  it("msg 与普通字符串里的明文密钥被打码（不只依赖字段名白名单）", () => {
    // 回归用例：调用方常把上游异常 message 拼进 msg，而字段名并不叫 apiKey。
    const output = redact("上游返回 401：Authorization: Bearer sk-live-abcdefghijklmnop") as string;
    expect(output).not.toContain("sk-live-abcdefghijklmnop");
    expect(output).toContain("[redacted]");

    const fromObject = redact({ detail: "api_key=sk-live-abcdefghijklmnop 无效" }) as Record<string, string>;
    expect(fromObject.detail).not.toContain("sk-live-abcdefghijklmnop");
  });

  it("Logger 落盘时 msg 里的密钥也被打码", async () => {
    const dir = await makeTempDir();
    try {
      const logger = new Logger({ dir: dir.path, now: () => new Date("2026-12-02T00:00:00.000Z") });
      logger.warn("upstream 401: Authorization: Bearer sk-live-abcdefghijklmnop");
      await logger.flush();
      const raw = await readFile(join(dir.path, "gateway-2026-12-02.jsonl"), "utf8");
      expect(raw).not.toContain("sk-live-abcdefghijklmnop");
      expect(JSON.parse(raw.trim()).msg).toContain("[redacted]");
    } finally {
      await dir.cleanup();
    }
  });

  it("超长字符串被截断，避免正文被塞进 message 字段", () => {
    const long = "字".repeat(1000);
    const output = redact({ msg: long }) as Record<string, string>;
    expect((output.msg as string).length).toBeLessThan(600);
  });
});

describe("Logger", () => {
  it("写盘内容不含 messages 正文与密钥", async () => {
    const dir = await makeTempDir();
    try {
      const logger = new Logger({ dir: dir.path, now: () => new Date("2026-12-02T00:00:00.000Z") });
      logger.info("chat.finished", {
        module: "chat",
        requestId: "r1",
        apiKey: "sk-should-not-appear",
        messages: [{ role: "user", content: "这段正文不能出现" }],
        messageChars: 9,
      });
      await logger.flush();
      const raw = await readFile(join(dir.path, "gateway-2026-12-02.jsonl"), "utf8");
      expect(raw).not.toContain("sk-should-not-appear");
      expect(raw).not.toContain("这段正文不能出现");
      expect(raw).toContain("\"messageChars\":9");
      const record = JSON.parse(raw.trim());
      expect(record.level).toBe("info");
      expect(record.msg).toBe("chat.finished");
      expect(record.ts).toBe("2026-12-02T00:00:00.000Z");
    } finally {
      await dir.cleanup();
    }
  });

  it("内存日志按时间顺序保留，recent 返回尾部", async () => {
    const logger = new Logger({ dir: null });
    logger.info("a");
    logger.warn("b");
    logger.error("c");
    expect(logger.recent(2).map((record) => record.msg)).toEqual(["b", "c"]);
  });
});
