import { describe, expect, it } from "vitest";
import { authed, makeGateway } from "./helpers.ts";

describe("GET /health", () => {
  it("无需 token 即可访问，返回契约字段", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({ method: "GET", url: "/health" });
      expect(response.statusCode).toBe(200);
      const body = response.json();
      expect(body).toMatchObject({ ok: true, version: "0.1.0", providers: 0 });
      expect(typeof body.uptimeMs).toBe("number");
      expect(body.uptimeMs).toBeGreaterThanOrEqual(0);
    } finally {
      await gw.close();
    }
  });
});

describe("鉴权", () => {
  it("缺少 X-WAI-Token 返回 401 且错误体结构固定", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({ method: "GET", url: "/v1/providers" });
      expect(response.statusCode).toBe(401);
      expect(response.json()).toEqual({
        error: { code: "Unauthorized", message: expect.any(String), retryable: false },
      });
    } finally {
      await gw.close();
    }
  });

  it("错误 token 返回 401", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "GET",
        url: "/v1/providers",
        headers: authed("wrong-token"),
      });
      expect(response.statusCode).toBe(401);
    } finally {
      await gw.close();
    }
  });

  it("正确 token 返回 200", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "GET",
        url: "/v1/providers",
        headers: authed(gw.token),
      });
      expect(response.statusCode).toBe(200);
      expect(response.json()).toEqual({ providers: [] });
    } finally {
      await gw.close();
    }
  });

  it("不在白名单的 Origin 返回 403", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "GET",
        url: "/v1/providers",
        headers: authed(gw.token, { origin: "https://evil.example.com" }),
      });
      expect(response.statusCode).toBe(403);
      expect(response.json().error.code).toBe("OriginNotAllowed");
    } finally {
      await gw.close();
    }
  });

  it("白名单 Origin 放行", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "GET",
        url: "/v1/providers",
        headers: authed(gw.token, { origin: "https://localhost:3000" }),
      });
      expect(response.statusCode).toBe(200);
    } finally {
      await gw.close();
    }
  });
});

describe("限流", () => {
  it("超过令牌桶容量返回 429 并带 retry-after", async () => {
    const gw = await makeGateway({ config: { rateLimit: { capacity: 2, refillPerSec: 1 } } });
    try {
      const hit = async (): Promise<number> =>
        (await gw.app.inject({ method: "GET", url: "/v1/providers", headers: authed(gw.token) })).statusCode;
      expect(await hit()).toBe(200);
      expect(await hit()).toBe(200);
      const limited = await gw.app.inject({
        method: "GET",
        url: "/v1/providers",
        headers: authed(gw.token),
      });
      expect(limited.statusCode).toBe(429);
      expect(limited.json().error.code).toBe("RateLimited");
      expect(limited.headers["retry-after"]).toBeDefined();
    } finally {
      await gw.close();
    }
  });
});

describe("Provider 管理", () => {
  it("POST 新增 Provider 后密钥不进入响应，hasSecret 为 true", async () => {
    const gw = await makeGateway();
    try {
      const created = await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: {
          id: "openai",
          label: "OpenAI",
          baseUrl: "https://api.openai.com/v1",
          model: "gpt-4o-mini",
          apiKey: "sk-should-never-leak",
        },
      });
      expect(created.statusCode).toBe(200);
      const body = created.json();
      expect(body.provider.hasSecret).toBe(true);
      expect(JSON.stringify(body)).not.toContain("sk-should-never-leak");

      const list = await gw.app.inject({ method: "GET", url: "/v1/providers", headers: authed(gw.token) });
      expect(list.json().providers).toHaveLength(1);
      expect(JSON.stringify(list.json())).not.toContain("sk-should-never-leak");
      expect(await gw.secrets.get("openai")).toBe("sk-should-never-leak");
    } finally {
      await gw.close();
    }
  });

  it("更新 Provider 不传 apiKey 时保留原密钥", async () => {
    const gw = await makeGateway();
    try {
      await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: { id: "p1", label: "P1", baseUrl: "http://127.0.0.1:11434/v1", model: "llama3", apiKey: "secret-1" },
      });
      await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: { id: "p1", label: "P1 renamed", baseUrl: "http://127.0.0.1:11434/v1", model: "llama3" },
      });
      expect(await gw.secrets.get("p1")).toBe("secret-1");
      const list = await gw.app.inject({ method: "GET", url: "/v1/providers", headers: authed(gw.token) });
      expect(list.json().providers[0].label).toBe("P1 renamed");
    } finally {
      await gw.close();
    }
  });

  it("拒绝带 Authorization 头的 Provider 配置（密钥必须走 apiKey）", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: {
          id: "bad",
          label: "Bad",
          baseUrl: "https://api.example.com/v1",
          model: "m",
          headers: { Authorization: "Bearer leaked" },
        },
      });
      expect(response.statusCode).toBe(400);
      expect(response.json().error.code).toBe("InvalidRequest");
    } finally {
      await gw.close();
    }
  });

  it("探测不存在的 Provider 返回 404", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/providers/missing/probe",
        headers: authed(gw.token),
      });
      expect(response.statusCode).toBe(404);
      expect(response.json().error.code).toBe("ProviderNotFound");
    } finally {
      await gw.close();
    }
  });
});

describe("会话持久化", () => {
  it("PUT 后 GET 能读回同一份消息", async () => {
    const gw = await makeGateway();
    try {
      const put = await gw.app.inject({
        method: "PUT",
        url: "/v1/sessions",
        headers: authed(gw.token),
        payload: {
          sessionId: "s1",
          title: "测试会话",
          messages: [
            { role: "user", content: "总结这份文档" },
            { role: "assistant", content: "好的" },
          ],
        },
      });
      expect(put.statusCode).toBe(200);
      const list = await gw.app.inject({ method: "GET", url: "/v1/sessions", headers: authed(gw.token) });
      expect(list.json().sessions[0]).toMatchObject({ sessionId: "s1", messageCount: 2 });

      const one = await gw.app.inject({ method: "GET", url: "/v1/sessions/s1", headers: authed(gw.token) });
      expect(one.json().session.messages[0].content).toBe("总结这份文档");
    } finally {
      await gw.close();
    }
  });

  it("读取不存在的会话返回 404", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({ method: "GET", url: "/v1/sessions/none", headers: authed(gw.token) });
      expect(response.statusCode).toBe(404);
    } finally {
      await gw.close();
    }
  });
});
