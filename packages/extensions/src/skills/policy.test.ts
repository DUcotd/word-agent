import { describe, expect, it } from "vitest";
import { evaluateSkillToolPolicy } from "./policy.js";
import type { SkillManifest } from "./types.js";

function manifest(overrides: Partial<SkillManifest> = {}): SkillManifest {
  return {
    name: "demo",
    description: "演示",
    version: "1.0.0",
    allowedTools: ["read_paragraphs", "set_superscript"],
    permissions: ["read-document", "write-document"],
    body: "# 正文",
    source: "user",
    ...overrides,
  };
}

describe("evaluateSkillToolPolicy", () => {
  it("授权范围内 → Allow", () => {
    const decision = evaluateSkillToolPolicy({ manifest: manifest(), toolName: "set_superscript" });
    expect(decision.allow).toBe(true);
    expect(decision.code).toBe("Allow");
  });

  it("工具不在 allowedTools → DenyUnauthorizedTool", () => {
    const decision = evaluateSkillToolPolicy({ manifest: manifest(), toolName: "delete_range" });
    expect(decision.allow).toBe(false);
    expect(decision.code).toBe("DenyUnauthorizedTool");
  });

  it("缺少所需权限 → 拒绝并列出缺失项", () => {
    const decision = evaluateSkillToolPolicy({
      manifest: manifest({ allowedTools: ["set_superscript"], permissions: ["read-document"] }),
      toolName: "set_superscript",
    });
    expect(decision.allow).toBe(false);
    expect(decision.reason).toContain("write-document");
  });

  it("imported 未显式授权 → 拒绝（即使 manifest 写了权限）", () => {
    const decision = evaluateSkillToolPolicy({ manifest: manifest({ source: "imported" }), toolName: "read_paragraphs" });
    expect(decision.allow).toBe(false);
    expect(decision.reason).toContain("未经用户显式授权");
  });

  it("imported 显式授权后按普通规则判定", () => {
    const decision = evaluateSkillToolPolicy({
      manifest: manifest({ source: "imported" }),
      toolName: "read_paragraphs",
      explicitlyGranted: true,
    });
    expect(decision.allow).toBe(true);
  });

  it("builtin / user 不需要显式授权", () => {
    expect(evaluateSkillToolPolicy({ manifest: manifest({ source: "builtin" }), toolName: "read_paragraphs" }).allow).toBe(true);
  });
});
