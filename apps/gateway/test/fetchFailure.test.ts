import { describe, expect, it } from "vitest";
import { describeFetchFailure, isRetryableConnectFailure } from "../src/providers/openaiClient.ts";

describe("isRetryableConnectFailure", () => {
  /*
   * 只重试「连接根本没建立」的错误：请求体没发出去，重试不会造成重复副作用。
   * 判宽了会把「已经送达但响应慢」也重试，导致重复计费；
   * 判窄了则每次网络抖动都直接失败给用户。
   */

  const withCause = (code: string) =>
    Object.assign(new Error("fetch failed"), { cause: Object.assign(new Error("connect"), { code }) });

  it("连接超时值得重试", () => {
    expect(isRetryableConnectFailure(withCause("UND_ERR_CONNECT_TIMEOUT"))).toBe(true);
  });

  it("连接被重置值得重试", () => {
    expect(isRetryableConnectFailure(withCause("ECONNRESET"))).toBe(true);
  });

  it("连接被拒绝值得重试（服务可能刚起来）", () => {
    expect(isRetryableConnectFailure(withCause("ECONNREFUSED"))).toBe(true);
  });

  it("域名解析失败不重试（重试也只是再失败一次）", () => {
    expect(isRetryableConnectFailure(withCause("ENOTFOUND"))).toBe(false);
  });

  it("证书错误不重试（重试解决不了证书问题）", () => {
    expect(isRetryableConnectFailure(withCause("CERT_HAS_EXPIRED"))).toBe(false);
  });

  it("普通异常不重试", () => {
    expect(isRetryableConnectFailure(new Error("something else"))).toBe(false);
    expect(isRetryableConnectFailure(null)).toBe(false);
  });
});

describe("describeFetchFailure", () => {
  /*
   * undici 的连接失败，error.message 永远只是 "fetch failed"——
   * 真正的原因在 error.cause 里。丢掉 cause 的结果是用户看到
   * "无法连接上游：fetch failed"，这句话对"是 DNS 错了、证书过期了、
   * 还是公司代理拦了"一个字都回答不了。
   *
   * 这个函数是排查连接问题唯一的线索来源。
   */

  it("保留原始 message", () => {
    expect(describeFetchFailure(new Error("fetch failed"))).toContain("fetch failed");
  });

  it("带上 cause.code（这是真正有用的那部分）", () => {
    const error = Object.assign(new Error("fetch failed"), {
      cause: Object.assign(new Error("getaddrinfo ENOTFOUND cf.example.com"), { code: "ENOTFOUND" }),
    });
    const text = describeFetchFailure(error);
    expect(text).toContain("fetch failed");
    expect(text).toContain("ENOTFOUND");
  });

  it("cause 只有 message 没有 code 时用 message", () => {
    const error = Object.assign(new Error("fetch failed"), { cause: new Error("socket hang up") });
    expect(describeFetchFailure(error)).toContain("socket hang up");
  });

  it("支持嵌套 cause（undici 有时套两层）", () => {
    const inner = Object.assign(new Error("connect ECONNREFUSED"), { code: "ECONNREFUSED" });
    const middle = Object.assign(new Error("connect failed"), { cause: inner });
    const error = Object.assign(new Error("fetch failed"), { cause: middle });
    expect(describeFetchFailure(error)).toContain("ECONNREFUSED");
  });

  it("没有任何信息的异常也给一句可读的话，不返回空串", () => {
    expect(describeFetchFailure({}).length).toBeGreaterThan(0);
    expect(describeFetchFailure(null).length).toBeGreaterThan(0);
  });

  it("重复的信息只出现一次（message 与 cause.message 常常相同）", () => {
    const error = Object.assign(new Error("fetch failed"), { cause: new Error("fetch failed") });
    const text = describeFetchFailure(error);
    expect(text.split("fetch failed").length - 1).toBe(1);
  });

  it("超长 cause 被截断，避免把整段堆栈塞进错误消息", () => {
    const error = Object.assign(new Error("fetch failed"), {
      cause: Object.assign(new Error("x".repeat(500)), { code: "ELONGCAUSE" }),
    });
    expect(describeFetchFailure(error).length).toBeLessThanOrEqual(200);
  });
});
