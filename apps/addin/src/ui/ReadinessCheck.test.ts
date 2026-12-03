import { describe, expect, it } from "vitest";
import { interpretHealth } from "./ReadinessCheck.js";

/**
 * 首次使用检查的价值在于"用户输入第一句话之前就知道缺什么"。
 *
 * 判断错了的后果很具体：
 * - 该报错时显示"一切就绪" → 用户发消息后撞上 401 或 "Failed to fetch"；
 * - 一切正常时仍显示警告 → 老用户每次开侧栏都被打扰，逐渐无视警告。
 *
 * 真实发生过：`/health` 不鉴权，所以它成功了完全不代表 token 是对的。
 * 检查清单三项全绿，用户一开口就 401，而原因（第一次使用还没填 token）他猜不到。
 */

const MESSAGES = { gatewayDown: "连不上 Gateway", noProvider: "还没配模型", unauthorized: "令牌不对" };

describe("interpretHealth", () => {
  it("health 为 null（连接失败）→ 网关不可用", () => {
    expect(interpretHealth(null, MESSAGES)).toEqual({
      gateway: "fail",
      auth: "fail",
      provider: "fail",
      detail: MESSAGES.gatewayDown,
    });
  });

  it("服务返回 ok=false → 同样按不可用处理", () => {
    const result = interpretHealth({ ok: false, providers: 0 }, MESSAGES);
    expect(result.gateway).toBe("fail");
    expect(result.detail).toBe(MESSAGES.gatewayDown);
  });

  it("网关通但没有模型 → 网关 ok、模型 fail", () => {
    const result = interpretHealth({ ok: true, providers: 0 }, MESSAGES);
    expect(result.gateway).toBe("ok");
    expect(result.auth).toBe("ok");
    expect(result.provider).toBe("fail");
    expect(result.detail).toBe(MESSAGES.noProvider);
  });

  it("有模型 → 全部就绪且没有提示文案（组件据此整块隐藏）", () => {
    const result = interpretHealth({ ok: true, providers: 1 }, MESSAGES);
    expect(result).toEqual({ gateway: "ok", auth: "ok", provider: "ok", detail: "" });
  });

  it("多个模型也算就绪", () => {
    expect(interpretHealth({ ok: true, providers: 3 }, MESSAGES).provider).toBe("ok");
  });
});

describe("鉴权探针", () => {
  it("网关活着但返回 401 → 网关 ok、令牌 fail、模型 fail", () => {
    const result = interpretHealth({ ok: true, providers: 1 }, MESSAGES, "unauthorized");
    expect(result.gateway).toBe("ok");
    expect(result.auth).toBe("fail");
    // 令牌都不对，就不该声称"模型可用"——那会让用户以为换个模型就好了。
    expect(result.provider).toBe("fail");
    expect(result.detail).toBe(MESSAGES.unauthorized);
  });

  it("令牌不对时优先报令牌，而不是报「没有模型」", () => {
    // health.providers 是 0 的情况：如果先判 providers，用户会去配模型，
    // 而他真正要改的是 token。顺序错了会把人带到错误的方向。
    const result = interpretHealth({ ok: true, providers: 0 }, MESSAGES, "unauthorized");
    expect(result.detail).toBe(MESSAGES.unauthorized);
  });

  it("令牌正常时不影响其余判断", () => {
    expect(interpretHealth({ ok: true, providers: 2 }, MESSAGES, "ok").detail).toBe("");
  });

  it("网关连不上时不把原因归到令牌上", () => {
    const result = interpretHealth(null, MESSAGES, "unreachable");
    expect(result.gateway).toBe("fail");
    expect(result.detail).toBe(MESSAGES.gatewayDown);
  });
});

describe("Provider 配置对不上", () => {
  /*
   * "有模型" ≠ "你选的那个模型存在"。
   * 默认设置写的是 openai-compatible / gpt-4o-mini，而 Gateway 上注册的
   * 可能是 sheapi / deepseek-v4-pro。两者不一致时，检查清单会全绿，
   * 第一句话却得到 ProviderNotFound。
   */
  const mismatch = "配置的 Provider ID 在 Gateway 上不存在";

  it("Provider ID 不在列表里 → provider fail 并给出可用项", () => {
    const result = interpretHealth({ ok: true, providers: 1 }, { ...MESSAGES, providerMismatch: mismatch }, "ok");
    expect(result.gateway).toBe("ok");
    expect(result.auth).toBe("ok");
    expect(result.provider).toBe("fail");
    expect(result.detail).toBe(mismatch);
  });

  it("Provider ID 匹配时不报错", () => {
    const result = interpretHealth({ ok: true, providers: 1 }, { ...MESSAGES }, "ok");
    expect(result.detail).toBe("");
  });

  it("令牌不对时优先报令牌（还没轮到比 Provider）", () => {
    const result = interpretHealth({ ok: true, providers: 1 }, { ...MESSAGES, providerMismatch: mismatch }, "unauthorized");
    expect(result.detail).toBe(MESSAGES.unauthorized);
  });
});
