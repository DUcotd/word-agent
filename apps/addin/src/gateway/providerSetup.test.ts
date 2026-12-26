import { afterEach, describe, expect, it, vi } from "vitest";
import { GatewayClient } from "./client.js";

/**
 * 「在侧栏里填模型地址和 API Key」这条链路的行为守卫。
 *
 * 为什么要测这条：它是用户唯一能自助完成配置的入口。
 * 一旦它把密钥写进错误文案、或者把空密钥当成"清空密钥"发出去，
 * 用户看到的是一句含糊的失败，而真正的原因（密钥被抹掉）永远不会显示。
 */

function makeClient(): GatewayClient {
  return new GatewayClient({
    baseUrl: "http://127.0.0.1:5178",
    token: "gw-token",
    nonceFactory: () => "nonce",
    now: () => 1,
  });
}

interface Call {
  url: string;
  init: RequestInit;
}

/** 按顺序返回预置响应，并记录每次调用的 URL 与请求体。 */
function stubFetch(responses: Array<() => Response | Promise<Response>>): Call[] {
  const calls: Call[] = [];
  let index = 0;
  vi.stubGlobal("fetch", async (url: string, init: RequestInit) => {
    calls.push({ url: String(url), init });
    const factory = responses[index] ?? responses[responses.length - 1]!;
    index += 1;
    return factory();
  });
  return calls;
}

const json = (body: unknown, status = 200): Response =>
  new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });

afterEach(() => {
  vi.unstubAllGlobals();
});

describe("在侧栏里注册模型服务", () => {
  it("成功后返回回显与上游能力", async () => {
    stubFetch([
      () => json({ provider: { id: "sheapi", model: "deepseek-v4-pro", hasSecret: true } }),
      () => json({ capability: { streaming: true, functionCalling: true, parallelToolCalls: false, source: "probed" } }),
    ]);

    const result = await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "https://cf.sheapi.cc/v1",
      model: "deepseek-v4-pro",
      apiKey: "sk-test",
    });

    expect(result.ok).toBe(true);
    expect(result.provider?.id).toBe("sheapi");
    expect(result.capability?.functionCalling).toBe(true);
  });

  it("填了密钥就把它放进请求体，并且只用 X-WAI-Token 鉴权", async () => {
    const calls = stubFetch([
      () => json({ provider: { id: "sheapi", model: "m", hasSecret: true } }),
      () => json({ capability: { streaming: true, functionCalling: true } }),
    ]);

    await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "https://cf.sheapi.cc/v1",
      model: "m",
      apiKey: "  sk-secret  ",
    });

    const body = JSON.parse(String(calls[0]!.init.body)) as Record<string, unknown>;
    // 前后空格必须去掉：用户从网页复制 key 时常带上换行/空格，带上去上游会 401。
    expect(body.apiKey).toBe("sk-secret");
    const headers = calls[0]!.init.headers as Record<string, string>;
    expect(headers["X-WAI-Token"]).toBe("gw-token");
    // 绝不能用 Authorization 头传密钥：那会把密钥带进 providers.json 与日志。
    expect(Object.keys(headers).map((k) => k.toLowerCase())).not.toContain("authorization");
  });

  it("密钥留空时请求体里没有 apiKey 字段（不能覆盖已保存的密钥）", async () => {
    const calls = stubFetch([
      () => json({ provider: { id: "sheapi", model: "m", hasSecret: true } }),
      () => json({ capability: { streaming: true, functionCalling: true } }),
    ]);

    await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "https://cf.sheapi.cc/v1",
      model: "m",
    });

    const body = JSON.parse(String(calls[0]!.init.body)) as Record<string, unknown>;
    expect(Object.keys(body)).not.toContain("apiKey");
  });

  it("注册被拒时把 Gateway 的原因原样带出，且不泄漏密钥", async () => {
    stubFetch([
      () =>
        json(
          {
            error: {
              code: "InvalidRequest",
              message: "Provider 参数不合法",
              detail: ["baseUrl: baseUrl 必须是 http(s) URL"],
            },
          },
          400,
        ),
    ]);

    const result = await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "not-a-url",
      model: "m",
      apiKey: "sk-very-secret-value",
    });

    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/Provider 参数不合法/);
    expect(result.message).toMatch(/baseUrl/);
    // 失败文案会被渲染到界面上，密钥绝不能出现在里面。
    expect(result.message).not.toMatch(/sk-very-secret-value/);
  });

  it("注册成功但探测失败时仍然算成功", async () => {
    stubFetch([
      () => json({ provider: { id: "sheapi", model: "m", hasSecret: true } }),
      () => json({ error: { message: "上游超时" } }, 504),
    ]);

    const result = await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "https://cf.sheapi.cc/v1",
      model: "m",
      apiKey: "sk-test",
    });

    // 已落盘就是已落盘：把"探测失败"说成"保存失败"会让用户重复注册。
    expect(result.ok).toBe(true);
    expect(result.capability).toBeNull();
  });

  it("不替网关决定 isLocal：未声明或 false 时不发送，仅显式 true 才发送", async () => {
    const provider = () => json({ provider: { id: "local-svc", model: "m", hasSecret: true } });
    const capability = () =>
      json({ capability: { streaming: true, functionCalling: true, parallelToolCalls: false, source: "probed" } });
    // 每次 saveProvider 先 POST 注册，再 GET 探测能力。
    const calls = stubFetch([provider, capability, provider, capability, provider, capability]);
    const base = { id: "local-svc", label: "Local", baseUrl: "http://127.0.0.1:11434/v1", model: "m" };
    const client = makeClient();

    await client.saveProvider(base);
    await client.saveProvider({ ...base, isLocal: false });
    await client.saveProvider({ ...base, isLocal: true });

    const bodyAt = (index: number): Record<string, unknown> =>
      JSON.parse(String(calls[index]!.init.body)) as Record<string, unknown>;
    // 不传 / 传 false 都不能替网关宣告 isLocal；否则 127.0.0.1 的本地模型会被当成远程要求外发确认。
    expect(bodyAt(0)).not.toHaveProperty("isLocal");
    expect(bodyAt(2)).not.toHaveProperty("isLocal");
    // 只有用户明确声明 true（局域网自建服务逃生口）时才随请求发出。
    expect(bodyAt(4).isLocal).toBe(true);
  });

  it("网络不通时返回可读原因而不是抛错", async () => {
    stubFetch([
      () => {
        throw new Error("connect ECONNREFUSED");
      },
    ]);

    const result = await makeClient().saveProvider({
      id: "sheapi",
      label: "SheAPI",
      baseUrl: "https://cf.sheapi.cc/v1",
      model: "m",
      apiKey: "sk-test",
    });

    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/ECONNREFUSED/);
  });
});
