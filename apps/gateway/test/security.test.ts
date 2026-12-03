import { describe, expect, it } from "vitest";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { ensureToken, isOriginAllowed, readTokenHeader, safeEqual } from "../src/security.ts";
import { makeTempDir } from "./helpers.ts";

describe("isOriginAllowed", () => {
  it("允许加载项常见的本地来源", () => {
    expect(isOriginAllowed("https://localhost:3000")).toBe(true);
    expect(isOriginAllowed("https://localhost")).toBe(true);
    expect(isOriginAllowed("http://localhost:5173")).toBe(true);
    expect(isOriginAllowed("https://127.0.0.1:8443")).toBe(true);
    expect(isOriginAllowed("http://127.0.0.1:5178")).toBe(true);
  });

  it("拒绝外部站点与伪装来源", () => {
    expect(isOriginAllowed("https://evil.example.com")).toBe(false);
    expect(isOriginAllowed("https://localhost.evil.com")).toBe(false);
    expect(isOriginAllowed("https://127.0.0.1.evil.com")).toBe(false);
    expect(isOriginAllowed("http://192.168.1.10:3000")).toBe(false);
  });

  it("无 Origin 的请求放行（非浏览器客户端无法被跨站伪造）", () => {
    expect(isOriginAllowed(undefined)).toBe(true);
    expect(isOriginAllowed(null)).toBe(true);
    expect(isOriginAllowed("")).toBe(true);
  });
});

describe("safeEqual", () => {
  it("相同字符串为 true，不同为 false", () => {
    expect(safeEqual("abc123", "abc123")).toBe(true);
    expect(safeEqual("abc123", "abc124")).toBe(false);
    expect(safeEqual("abc123", "abc1234")).toBe(false);
    expect(safeEqual("", "")).toBe(true);
  });
});

describe("readTokenHeader", () => {
  it("读取大小写不同的头并去空白", () => {
    expect(readTokenHeader({ "x-wai-token": "  tok  " })).toBe("tok");
    expect(readTokenHeader({ "X-WAI-Token": "tok" })).toBeNull();
    expect(readTokenHeader({})).toBeNull();
    expect(readTokenHeader({ "x-wai-token": "   " })).toBeNull();
  });
});

describe("ensureToken", () => {
  it("首次启动生成 token 并落盘，第二次启动复用同一 token", async () => {
    const dir = await makeTempDir();
    try {
      const file = join(dir.path, "gateway.token");
      const first = await ensureToken(file, { restrictAcl: false });
      expect(first.created).toBe(true);
      expect(first.token).toHaveLength(64);
      const stored = (await readFile(file, "utf8")).trim();
      expect(stored).toBe(first.token);

      const second = await ensureToken(file, { restrictAcl: false });
      expect(second.created).toBe(false);
      expect(second.token).toBe(first.token);
    } finally {
      await dir.cleanup();
    }
  });

  it("token 文件内容过短时视为无效并重新生成", async () => {
    const dir = await makeTempDir();
    try {
      const file = join(dir.path, "gateway.token");
      const { writeFile } = await import("node:fs/promises");
      await writeFile(file, "short\n", "utf8");
      const result = await ensureToken(file, { restrictAcl: false });
      expect(result.created).toBe(true);
      expect(result.token.length).toBe(64);
    } finally {
      await dir.cleanup();
    }
  });
});
