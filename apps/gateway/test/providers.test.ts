import { describe, expect, it } from "vitest";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import { SecretStore } from "../src/providers/secrets.ts";
import { ProviderStore, isPrivateHost } from "../src/providers/store.ts";
import { probeProvider } from "../src/providers/probe.ts";
import { OpenAiCompatibleClient } from "../src/providers/openaiClient.ts";
import { providerInputSchema } from "../src/providers/types.ts";
import { fakeUpstream, makeTempDir, sseResponse } from "./helpers.ts";

async function makeStores(): Promise<{
  dir: Awaited<ReturnType<typeof makeTempDir>>;
  secrets: SecretStore;
  providers: ProviderStore;
}> {
  const dir = await makeTempDir();
  const secrets = new SecretStore(join(dir.path, "secrets.json"), { restrictAcl: false });
  const providers = new ProviderStore(join(dir.path, "providers.json"), { secrets });
  return { dir, secrets, providers };
}

describe("SecretStore", () => {
  it("读写删除密钥，落盘文件不含明文以外的字段", async () => {
    const { dir, secrets } = await makeStores();
    try {
      await secrets.set("p1", "sk-1");
      expect(await secrets.get("p1")).toBe("sk-1");
      expect(await secrets.has("p1")).toBe(true);
      expect(await secrets.ids()).toEqual(["p1"]);
      await secrets.delete("p1");
      expect(await secrets.get("p1")).toBeNull();
      // 幂等：重复删除不报错
      await secrets.delete("p1");
    } finally {
      await dir.cleanup();
    }
  });

  it("空字符串视为删除", async () => {
    const { dir, secrets } = await makeStores();
    try {
      await secrets.set("p1", "sk-1");
      await secrets.set("p1", "   ");
      expect(await secrets.has("p1")).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });
});

describe("ProviderStore：密钥与服务地址绑定", () => {
  /*
   * 密钥是**发给某个地址**的凭证。
   * 用户把 baseUrl 从自己的服务商改成另一家（或改成一个中间人地址）时，
   * 如果密钥还留着，下一次请求就会把原服务商的密钥发给新地址——
   * 而用户完全不知道这件事发生过。
   */
  it("地址变化时清除旧密钥，并要求重新填写", async () => {
    const { dir, secrets, providers } = await makeStores();
    try {
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://a.example.com/v1", model: "m", apiKey: "sk-a" });
      expect(await secrets.has("p1")).toBe(true);

      const updated = await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://b.example.com/v1", model: "m" });
      expect(updated.keyRevoked).toBe(true);
      expect(await secrets.has("p1")).toBe(false);
      expect(updated.hasSecret).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });

  it("地址不变时保留密钥（改个模型名不该把 Key 清空）", async () => {
    const { dir, secrets, providers } = await makeStores();
    try {
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://a.example.com/v1", model: "m1", apiKey: "sk-a" });
      const updated = await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://a.example.com/v1", model: "m2" });
      expect(updated.keyRevoked).toBe(false);
      expect(await secrets.get("p1")).toBe("sk-a");
    } finally {
      await dir.cleanup();
    }
  });

  it("同时改地址并给新密钥时，存的是新密钥", async () => {
    const { dir, secrets, providers } = await makeStores();
    try {
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://a.example.com/v1", model: "m", apiKey: "sk-a" });
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://b.example.com/v1", model: "m", apiKey: "sk-b" });
      expect(await secrets.get("p1")).toBe("sk-b");
    } finally {
      await dir.cleanup();
    }
  });
});

describe("ProviderStore：isLocal 不能由调用方随意声明", () => {
  /*
   * isLocal 是**数据外发授权**的开关：标成 local 就免掉了 vendorConsent。
   * 之前 「input.isLocal ?? existing?.isLocal ?? isLocalUrl(...)」 允许调用方
   * 把任意远程地址标成本地，网关只看到 isLocal=true 就放行。
   */
  it("远程地址即使声明 isLocal=true 也不会被当成本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      const record = await providers.upsert({
        id: "p1", label: "P1", baseUrl: "https://api.example.com/v1", model: "m", apiKey: "sk", isLocal: true,
      });
      expect(record.isLocal).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });

  it("回环地址自动识别为本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      const record = await providers.upsert({ id: "local", label: "Local", baseUrl: "http://127.0.0.1:11434/v1", model: "m" });
      expect(record.isLocal).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  it("局域网地址可以显式声明为本地（自建推理服务）", async () => {
    const { dir, providers } = await makeStores();
    try {
      const record = await providers.upsert({
        id: "lan", label: "LAN", baseUrl: "http://192.168.1.20:11434/v1", model: "m", isLocal: true,
      });
      expect(record.isLocal).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  it("已存在的本地 Provider 改到远程地址后不再是本地（旧标记不能跟着走）", async () => {
    const { dir, providers } = await makeStores();
    try {
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "http://127.0.0.1:11434/v1", model: "m", isLocal: true });
      const moved = await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://api.example.com/v1", model: "m", isLocal: true });
      expect(moved.isLocal).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });
});

describe("ProviderStore", () => {
  it("upsert 后重新加载仍能读回（跨进程持久化）", async () => {
    const { dir, secrets, providers } = await makeStores();
    try {
      await providers.upsert({
        id: "p1",
        label: "P1",
        baseUrl: "https://api.example.com/v1/",
        model: "m1",
        apiKey: "sk",
      });
      const reopened = new ProviderStore(join(dir.path, "providers.json"), { secrets });
      const list = await reopened.list();
      expect(list).toHaveLength(1);
      // 尾部斜杠被规范化，避免拼接出 //chat/completions
      expect(list[0]?.baseUrl).toBe("https://api.example.com/v1");
      expect(list[0]?.hasSecret).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  it("默认能力档案 fail-closed（未探测即不支持）", async () => {
    const { dir, providers } = await makeStores();
    try {
      const created = await providers.upsert({
        id: "p1",
        label: "P1",
        baseUrl: "https://api.example.com/v1",
        model: "m1",
      });
      expect(created.capability).toMatchObject({
        streaming: false,
        functionCalling: false,
        parallelToolCalls: false,
        structuredOutput: false,
        source: "declared",
      });
    } finally {
      await dir.cleanup();
    }
  });

  it("用户覆盖能力后 source 变为 user-override，改模型会回落 declared", async () => {
    const { dir, providers } = await makeStores();
    try {
      await providers.upsert({
        id: "p1",
        label: "P1",
        baseUrl: "https://api.example.com/v1",
        model: "m1",
        capability: { streaming: true, functionCalling: true },
      });
      const listed = await providers.get("p1");
      expect(listed?.capability.source).toBe("user-override");
      expect(listed?.capability.streaming).toBe(true);

      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://api.example.com/v1", model: "m2" });
      const after = await providers.get("p1");
      expect(after?.capability.source).toBe("declared");
    } finally {
      await dir.cleanup();
    }
  });

  it("删除 Provider 同时删除密钥", async () => {
    const { dir, providers, secrets } = await makeStores();
    try {
      await providers.upsert({ id: "p1", label: "P1", baseUrl: "https://x/v1", model: "m", apiKey: "sk" });
      expect(await providers.remove("p1")).toBe(true);
      expect(await providers.remove("p1")).toBe(false);
      expect(await secrets.has("p1")).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });
});

describe("providerInputSchema", () => {
  it("拒绝非 http(s) 的 baseUrl 与非法 id", () => {
    expect(
      providerInputSchema.safeParse({ id: "p1", label: "l", baseUrl: "file:///etc/passwd", model: "m" }).success,
    ).toBe(false);
    expect(
      providerInputSchema.safeParse({ id: "-bad", label: "l", baseUrl: "https://x/v1", model: "m" }).success,
    ).toBe(false);
    expect(
      providerInputSchema.safeParse({ id: "p1", label: "l", baseUrl: "https://x/v1", model: "m", extra: 1 }).success,
    ).toBe(false);
  });
});

describe("probeProvider", () => {
  it("探测成功时逐项记录能力", async () => {
    const upstream = fakeUpstream((url) => {
      if (url.endsWith("/models")) {
        return new Response(JSON.stringify({ data: [{ id: "fake-model" }] }), { status: 200 });
      }
      if (url.endsWith("/chat/completions")) {
        const body = JSON.parse(String(upstream.calls.at(-1)?.init?.body ?? "{}")) as {
          stream?: boolean;
          tools?: unknown[];
          response_format?: unknown;
        };
        if (body.stream) {
          return sseResponse(['data: {"choices":[{"delta":{"content":"pong"}}]}\n\n', "data: [DONE]\n\n"]);
        }
        if (body.response_format) {
          return new Response(JSON.stringify({ choices: [{ message: { content: '{"ok":true}' } }] }), {
            status: 200,
          });
        }
        const toolCalls =
          Array.isArray(body.tools) && body.tools.length >= 2
            ? [
                { id: "c1", function: { name: "gateway_probe", arguments: '{"ok":true}' } },
                { id: "c2", function: { name: "gateway_probe_second", arguments: '{"value":"a"}' } },
              ]
            : [{ id: "c1", function: { name: "gateway_probe", arguments: '{"ok":true}' } }];
        return new Response(JSON.stringify({ choices: [{ message: { tool_calls: toolCalls } }] }), { status: 200 });
      }
      return new Response("not found", { status: 404 });
    });
    const dir = await makeTempDir();
    try {
      const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
      const result = await probeProvider(
        {
          id: "fake",
          label: "Fake",
          baseUrl: "https://fake.local/v1",
          model: "fake-model",
          capability: {
            providerId: "fake",
            model: "fake-model",
            streaming: false,
            functionCalling: false,
            parallelToolCalls: false,
            structuredOutput: false,
            visionInput: false,
            contextWindow: 0,
            maxOutputTokens: 0,
            reasoningParams: {},
            strictToolSchema: false,
            verifiedAt: "2026-12-02T00:00:00.000Z",
            source: "declared",
          },
          isLocal: false,
          enabled: true,
          headers: {},
          createdAt: "2026-12-02T00:00:00.000Z",
          updatedAt: "2026-12-02T00:00:00.000Z",
        },
        { apiKey: "sk", client, timeoutMs: 5000 },
      );
      expect(result.capability.source).toBe("probed");
      expect(result.capability.streaming).toBe(true);
      expect(result.capability.functionCalling).toBe(true);
      expect(result.capability.parallelToolCalls).toBe(true);
      expect(result.capability.structuredOutput).toBe(true);
      expect(result.checks.map((check) => check.id)).toContain("models");
      expect(result.checks.every((check) => check.ok)).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  it("上游不可达时全部能力为 false，但不抛异常", async () => {
    const upstream = fakeUpstream(() => {
      throw new TypeError("fetch failed");
    });
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    const result = await probeProvider(
      {
        id: "dead",
        label: "Dead",
        baseUrl: "https://dead.local/v1",
        model: "m",
        capability: {
          providerId: "dead",
          model: "m",
          streaming: false,
          functionCalling: false,
          parallelToolCalls: false,
          structuredOutput: false,
          visionInput: false,
          contextWindow: 0,
          maxOutputTokens: 0,
          reasoningParams: {},
          strictToolSchema: false,
          verifiedAt: "2026-12-02T00:00:00.000Z",
          source: "declared",
        },
        isLocal: false,
        enabled: true,
        headers: {},
        createdAt: "2026-12-02T00:00:00.000Z",
        updatedAt: "2026-12-02T00:00:00.000Z",
      },
      { apiKey: null, client, timeoutMs: 2000 },
    );
    expect(result.capability.streaming).toBe(false);
    expect(result.capability.functionCalling).toBe(false);
    expect(result.checks.every((check) => !check.ok)).toBe(true);
  });
});

describe("ProviderStore：isLocal 只由地址决定", () => {
  /*
   * 回归守卫：侧栏曾无条件发 `isLocal: false`，而旧 upsert 是
   * `input.isLocal ?? existing?.isLocal ?? isLocalUrl(...)`——
   * ?? 一旦拿到调用方的 false 就短路，再也不会去看地址。
   * 结果是 127.0.0.1 上的本地模型被当成远程，每次对话都要求"确认外发"，
   * 而那个确认按钮当时根本不存在，用户彻底卡死。
   */
  it("调用方声明 isLocal:false 时，本地地址仍然判定为本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      const view = await providers.upsert({
        id: "magpie",
        label: "magpie",
        baseUrl: "http://127.0.0.1:3425/v1",
        model: "group/never-stuck",
        isLocal: false,
      });
      expect(view.isLocal).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  it("localhost / ::1 同样判定为本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      for (const [id, baseUrl] of [
        ["a", "http://localhost:8080/v1"],
        ["b", "http://[::1]:8080/v1"],
      ] as const) {
        const view = await providers.upsert({ id, label: id, baseUrl, model: "m" });
        expect(view.isLocal).toBe(true);
      }
    } finally {
      await dir.cleanup();
    }
  });

  it("公网地址即使声明 isLocal:true 也不算本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      const view = await providers.upsert({
        id: "cloud",
        label: "Cloud",
        baseUrl: "https://cf.sheapi.cc/v1",
        model: "m",
        isLocal: true,
      });
      expect(view.isLocal).toBe(false);
    } finally {
      await dir.cleanup();
    }
  });

  it("以 fc/fd 开头的公网域名不会被当成 IPv6 私有地址", () => {
    // 只有真正含冒号的 IPv6 字面量才做 ULA/link-local 前缀判断。
    for (const url of ["https://fdic.gov/v1", "https://fc.example.com/v1", "https://fd-cdn.example/v1"]) {
      expect(isPrivateHost(url), url).toBe(false);
    }
    expect(isPrivateHost("http://[fd00::1]:8080/v1")).toBe(true);
    expect(isPrivateHost("http://[fc00::1]:8080/v1")).toBe(true);
    expect(isPrivateHost("http://[fe80::1]:8080/v1")).toBe(true);
    expect(isPrivateHost("http://[::1]:8080/v1")).toBe(true);
    expect(isPrivateHost("http://[2001:db8::1]:8080/v1")).toBe(false);
    expect(isPrivateHost("https://api.example.com/v1")).toBe(false);
    expect(isPrivateHost("http://192.168.1.50:8080/v1")).toBe(true);
  });

  it("局域网私有网段允许显式声明为本地", async () => {
    const { dir, providers } = await makeStores();
    try {
      const view = await providers.upsert({
        id: "lan",
        label: "LAN",
        baseUrl: "http://192.168.1.50:8080/v1",
        model: "m",
        isLocal: true,
      });
      expect(view.isLocal).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });

  /*
   * 坏记录已经在盘上了：只修 upsert 不够，读盘时也必须按地址重算，
   * 否则用户必须手动重存一遍 Provider 才能恢复。
   */
  it("读盘时纠正历史上写坏的 isLocal=false", async () => {
    const { dir, secrets } = await makeStores();
    try {
      const filePath = join(dir.path, "providers.json");
      await writeFile(
        filePath,
        JSON.stringify({
          version: 1,
          providers: [
            {
              id: "magpie",
              label: "magpie",
              baseUrl: "http://127.0.0.1:3425/v1",
              model: "group/never-stuck",
              capability: {
                providerId: "magpie",
                model: "group/never-stuck",
                streaming: true,
                functionCalling: true,
                parallelToolCalls: true,
                structuredOutput: true,
                visionInput: false,
                contextWindow: 0,
                maxOutputTokens: 0,
                reasoningParams: {},
                strictToolSchema: true,
                verifiedAt: "2026-12-02T16:38:10.189Z",
                source: "probed",
              },
              isLocal: false,
              enabled: true,
              headers: {},
              createdAt: "2026-12-02T16:15:12.181Z",
              updatedAt: "2026-12-02T16:38:21.726Z",
            },
          ],
        }),
        "utf8",
      );
      const fresh = new ProviderStore(filePath, { secrets });
      const view = await fresh.get("magpie");
      expect(view?.isLocal).toBe(true);
    } finally {
      await dir.cleanup();
    }
  });
});
