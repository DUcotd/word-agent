import { describe, expect, it } from "vitest";
import type { ToolCall, ToolSpec } from "@word-agent/protocol";
import { createDefaultScope, createScopeAuthorization, isCallWithinScope } from "./planBuilder.js";

/**
 * 任务授权是"自主模式"的安全边界，判错的方向只有两个，且都很糟：
 * 判宽了 → 用户没批准的操作被执行；判严了 → "自主"名不副实，每步都要点批准。
 * 因此这里把四条判定逐条钉死，并额外验证"默认白名单不含高风险工具"。
 */

function spec(name: string, riskLevel: ToolSpec["riskLevel"], sideEffect: ToolSpec["sideEffect"] = "write"): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect,
    supportsDryRun: true,
    riskLevel,
  };
}

const SPECS = new Map<string, ToolSpec>([
  ["format_text", spec("format_text", "medium")],
  ["delete_range", spec("delete_range", "high")],
  ["read_doc", spec("read_doc", "low", "read")],
]);

const CALL = (name: string): ToolCall => ({ id: "c1", name, arguments: "{}" });

const NOW = new Date("2026-12-02T10:00:00.000Z");

describe("isCallWithinScope", () => {
  const scope = createScopeAuthorization({
    documentId: "d1",
      documentVersion: "v1",
    allowedTools: ["format_text"],
    riskCeiling: "medium",
    maxOperations: 3,
    now: NOW,
  });

  it("白名单内且未过期时放行", () => {
    expect(
      isCallWithinScope({ scope, call: CALL("format_text"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(true);
  });

  it("没有授权时一律拒绝（失败关闭）", () => {
    expect(
      isCallWithinScope({ scope: null, call: CALL("format_text"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(false);
  });

  it("工具不在白名单时拒绝", () => {
    expect(
      isCallWithinScope({ scope, call: CALL("delete_range"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(false);
  });

  it("超出操作数预算时拒绝", () => {
    expect(
      isCallWithinScope({ scope, call: CALL("format_text"), specs: SPECS, executedOperations: 3, now: NOW }),
    ).toBe(false);
  });

  it("授权过期后拒绝——这是「授权一次永久放行」的防线", () => {
    const later = new Date(NOW.getTime() + 31 * 60_000);
    expect(
      isCallWithinScope({ scope, call: CALL("format_text"), specs: SPECS, executedOperations: 0, now: later }),
    ).toBe(false);
  });

  it("风险高于上限时拒绝", () => {
    const lowCeiling = createScopeAuthorization({
      documentId: "d1",
      documentVersion: "v1",
      allowedTools: ["format_text"],
      riskCeiling: "low",
      now: NOW,
    });
    expect(
      isCallWithinScope({ scope: lowCeiling, call: CALL("format_text"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(false);
  });

  it("未知工具不因「不认识」而放行", () => {
    expect(
      isCallWithinScope({ scope, call: CALL("no_such_tool"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(false);
  });
});

describe("createDefaultScope", () => {
  it("默认白名单包含格式类工具", () => {
    const scope = createDefaultScope({ documentId: "d1",
      documentVersion: "v1", allowedTools: ["format_text", "apply_style"], now: NOW });
    expect(scope.allowedTools).toEqual(["format_text", "apply_style"]);
  });

  it("默认风险上限是 medium，TTL 30 分钟", () => {
    const scope = createDefaultScope({ documentId: "d1",
      documentVersion: "v1", allowedTools: [], now: NOW });
    expect(scope.riskCeiling).toBe("medium");
    expect(new Date(scope.expiresAt).getTime() - NOW.getTime()).toBe(30 * 60_000);
  });

  it("即使调用方误把 delete_range 放进白名单，风险上限仍会拦住它", () => {
    const scope = createDefaultScope({ documentId: "d1",
      documentVersion: "v1", allowedTools: ["delete_range"], now: NOW });
    expect(
      isCallWithinScope({ scope, call: CALL("delete_range"), specs: SPECS, executedOperations: 0, now: NOW }),
    ).toBe(false);
  });
});
