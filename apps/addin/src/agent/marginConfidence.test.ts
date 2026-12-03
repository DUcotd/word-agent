import { describe, expect, it } from "vitest";
import { hasUnreliableMargin } from "./toolExecutor.js";

/**
 * 页边距推断的方向性偏差，必须传给模型。
 *
 * 服务端（pdf-analyzer）用「全文档正文块外接矩形」反推页边距：
 * - `top` / `left` 是 `lower-bound`（可靠下界）；
 * - `right` / `bottom` 是 `upper-bound`（**可能高估**）。
 *
 * 高估的后果很具体：正文区比实际小 → 真实留白被算进页边距 →
 * 模型看到「未发现异常留白」，而用户明明看到那一页底部空了一大块。
 *
 * 服务端一直在发这个信号（README 第 90 行专门解释），
 * 但 addin 把它声明成了 `number`（实际是对象），所以从来没被读过。
 */

describe("页边距可靠性判定", () => {
  it("右/下是上界时，判为不可靠", () => {
    expect(hasUnreliableMargin({ top: "lower-bound", left: "lower-bound", right: "upper-bound", bottom: "upper-bound" })).toBe(true);
  });

  it("只有右边是上界时，也判为不可靠", () => {
    expect(hasUnreliableMargin({ top: "lower-bound", left: "lower-bound", right: "upper-bound", bottom: "lower-bound" })).toBe(true);
  });

  it("四边都是下界时，判为可靠", () => {
    expect(hasUnreliableMargin({ top: "lower-bound", left: "lower-bound", right: "lower-bound", bottom: "lower-bound" })).toBe(false);
  });

  it("没有置信度信息时，不制造警告", () => {
    // 服务端没发这个字段时不该凭空报警——那会让模型对每次测量都犹豫。
    expect(hasUnreliableMargin(undefined)).toBe(false);
  });

  it("默认值 assumed 不触发警告（服务端在拿不到几何时用它）", () => {
    expect(hasUnreliableMargin({ top: "assumed", left: "assumed", right: "assumed", bottom: "assumed" })).toBe(false);
  });
});