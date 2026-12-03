import { describe, expect, it } from "vitest";
import { join } from "node:path";
import { SecretStore } from "../src/providers/secrets.ts";
import { ProviderStore } from "../src/providers/store.ts";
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
