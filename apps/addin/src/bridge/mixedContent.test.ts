import { describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { resolveBaseUrl } from "./http.js";
import { DEFAULT_BRIDGE_URL } from "../state/settings.js";

/**
 * https 页面不能直连 http 本地服务。
 *
 * 实测症状：Gateway 明明在 5178 监听、/health 返回 ok:true，
 * 侧栏却显示「连不上本地 Gateway」。
 *
 * 原因：任务窗格跑在 https://localhost:3000，而默认地址是 http://127.0.0.1:5178。
 * 浏览器把这种请求判为混合内容并**直接拦截**——请求根本没发出去。
 *
 * 用户看到的错误完全指向错误的方向：他会去检查服务有没有启动，
 * 而服务一直好好的。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

describe("本地服务地址改写", () => {
  it("端口映射表与 vite 代理配置一一对应", () => {
    /*
     * 改了一处忘了另一处，就会出现「改写到 /__gw 但代理没配」——
     * 请求 404，症状和原来的混合内容一样难查。
     */
    const http = readFileSync(resolve(srcRoot, "bridge/http.ts"), "utf8");
    const vite = readFileSync(resolve(srcRoot, "../vite.config.ts"), "utf8");
    const ports = [...http.matchAll(/"(\d+)":\s*"\/(__\w+)"/g)].map((m) => ({ port: m[1], prefix: m[2] }));
    expect(ports.length).toBeGreaterThan(0);
    for (const entry of ports) {
      // vite 里写成 "/__gw"（带前导斜杠），映射表里是不带斜杠的前缀。
      expect(vite, `vite 缺少 ${entry.prefix} 的代理配置`).toContain(`"/${entry.prefix}"`);
    }
  });

  it("http 页面（浏览器内调试）不改写", () => {
    // 没有 window 时按原样返回，避免把能用的直连地址换成不存在的代理路径。
    expect(resolveBaseUrl("http://127.0.0.1:5178")).toBe("http://127.0.0.1:5178");
  });

  it("末尾斜杠会被去掉", () => {
    expect(resolveBaseUrl("http://127.0.0.1:5178///")).toBe("http://127.0.0.1:5178");
  });

  it("routes both the current and saved development bridge defaults to Vite", () => {
    vi.stubGlobal("window", { location: new URL("https://localhost:3000/index.html") });
    try {
      expect(resolveBaseUrl(DEFAULT_BRIDGE_URL)).toBe("/__bridge");
      expect(resolveBaseUrl("http://127.0.0.1:5179")).toBe("/__bridge");
      expect(resolveBaseUrl("http://127.0.0.1:54321")).toBe("http://127.0.0.1:54321");
    } finally {
      vi.unstubAllGlobals();
    }
  });
});
