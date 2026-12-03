import { describe, expect, it } from "vitest";
import { DEFAULT_PORT, LOOPBACK_HOST, defaultDataDir, resolveConfig } from "../src/config.ts";
import { withRequestTimeout } from "../src/limits/timeout.ts";
import { GatewayError } from "../src/errors.ts";
import { SessionStore } from "../src/sessions/store.ts";
import { makeTempDir } from "./helpers.ts";
import { join } from "node:path";

describe("resolveConfig", () => {
  it("缺省值可安全启动：回环地址 + 默认端口 + 限流开启", () => {
    const config = resolveConfig({ LOCALAPPDATA: "C:\\Users\\test\\AppData\\Local" });
    // 无论环境变量怎么写，监听地址都不允许改成 0.0.0.0
    expect(config.host).toBe(LOOPBACK_HOST);
    expect(config.port).toBe(DEFAULT_PORT);
    expect(config.rateLimit).toEqual({ capacity: 60, refillPerSec: 2 });
    expect(config.tokenFile).toBe(
      join("C:\\Users\\test\\AppData\\Local", "WordAgent", "gateway.token"),
    );
  });

  it("环境变量可覆盖端口、目录、超时与限流", () => {
    const config = resolveConfig({
      WAI_GATEWAY_PORT: "6001",
      WAI_GATEWAY_DATA_DIR: "D:\\wai",
      WAI_GATEWAY_TIMEOUT_MS: "5000",
      WAI_GATEWAY_IDLE_TIMEOUT_MS: "1000",
      WAI_GATEWAY_RATE_CAPACITY: "0",
      WAI_REQUIRE_VENDOR_CONSENT: "0",
    });
    expect(config.port).toBe(6001);
    expect(config.dataDir).toBe("D:\\wai");
    expect(config.requestTimeoutMs).toBe(5000);
    expect(config.idleTimeoutMs).toBe(1000);
    // capacity=0 表示关闭限流（单机调试）
    expect(config.rateLimit).toBeNull();
    expect(config.requireVendorConsent).toBe(false);
  });

  it("非法数字回落默认值，不会把 NaN 传下去", () => {
    const config = resolveConfig({ WAI_GATEWAY_PORT: "abc" });
    expect(config.port).toBe(DEFAULT_PORT);
  });

  it("没有 LOCALAPPDATA 时回落到用户主目录下的隐藏目录", () => {
    const dir = defaultDataDir({});
    expect(dir.endsWith(".word-agent")).toBe(true);
    expect(dir.length).toBeGreaterThan(".word-agent".length);
  });
});

describe("withRequestTimeout", () => {
  it("超时抛 RequestTimeout 且可重试", async () => {
    const controller = new AbortController();
    await expect(
      withRequestTimeout(() => new Promise((resolve) => setTimeout(resolve, 500)), 10, controller.signal),
    ).rejects.toMatchObject({ code: "RequestTimeout", retryable: true });
  });

  it("signal 已中止时立即抛 Cancelled", async () => {
    const controller = new AbortController();
    controller.abort();
    await expect(withRequestTimeout(async () => 1, 1000, controller.signal)).rejects.toBeInstanceOf(GatewayError);
  });

  it("正常完成时透传结果", async () => {
    const controller = new AbortController();
    await expect(withRequestTimeout(async () => "ok", 1000, controller.signal)).resolves.toBe("ok");
  });
});

describe("SessionStore", () => {
  it("超过压缩阈值后重写文件，回放结果不变", async () => {
    const dir = await makeTempDir();
    try {
      const file = join(dir.path, "sessions.jsonl");
      const store = new SessionStore(file, { compactAfterLines: 3 });
      for (let index = 0; index < 6; index += 1) {
        await store.put({
          sessionId: "s1",
          title: `第 ${index} 次`,
          messages: [{ role: "user", content: `消息 ${index}` }],
        });
      }
      const reopened = new SessionStore(file);
      const session = await reopened.get("s1");
      expect(session?.title).toBe("第 5 次");
      expect(session?.messages).toHaveLength(1);
    } finally {
      await dir.cleanup();
    }
  });

  it("删除后重新加载不再返回该会话", async () => {
    const dir = await makeTempDir();
    try {
      const file = join(dir.path, "sessions.jsonl");
      const store = new SessionStore(file);
      await store.put({ sessionId: "s1", messages: [{ role: "user", content: "你好世界" }] });
      expect((await store.list())[0]?.title).toBe("你好世界");
      expect(await store.remove("s1")).toBe(true);
      expect(await store.remove("s1")).toBe(false);
      const reopened = new SessionStore(file);
      expect(await reopened.get("s1")).toBeNull();
    } finally {
      await dir.cleanup();
    }
  });
});
