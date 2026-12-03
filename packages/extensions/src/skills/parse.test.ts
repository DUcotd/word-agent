import { describe, expect, it } from "vitest";
import { applyImportPolicy, parseSkillMarkdown, validateSkill, withSource } from "./parse.js";
import type { SkillManifest } from "./types.js";

const VALID = [
  "---",
  "name: citation-formatting",
  "description: 把引用标记改成上标。",
  "version: 1.0.0",
  "allowedTools:",
  "  - scan_citations",
  "  - set_superscript",
  "permissions:",
  "  - read-document",
  "  - write-document",
  "---",
  "",
  "# 引用上标",
  "",
  "正文内容。",
  "",
].join("\n");

function manifestOf(overrides: Partial<SkillManifest> = {}): SkillManifest {
  return {
    name: "demo",
    description: "演示用",
    version: "1.0.0",
    allowedTools: ["read_paragraphs"],
    permissions: ["read-document"],
    body: "# 正文",
    source: "user",
    ...overrides,
  };
}

describe("parseSkillMarkdown", () => {
  it("解析合法 frontmatter 与正文", () => {
    const { manifest, errors } = parseSkillMarkdown(VALID);
    expect(errors).toEqual([]);
    expect(manifest.name).toBe("citation-formatting");
    expect(manifest.version).toBe("1.0.0");
    expect(manifest.allowedTools).toEqual(["scan_citations", "set_superscript"]);
    expect(manifest.permissions).toEqual(["read-document", "write-document"]);
    expect(manifest.body).toContain("# 引用上标");
    expect(manifest.source).toBe("user");
  });

  it("支持行内数组写法与引号", () => {
    const raw = [
      "---",
      'name: "demo-skill"',
      "description: '带引号的描述'",
      "version: 2.0.0-beta.1",
      "allowedTools: [read_paragraphs, search_text]",
      "permissions: [read-document]",
      "---",
      "正文",
    ].join("\n");
    const { manifest, errors } = parseSkillMarkdown(raw);
    expect(errors).toEqual([]);
    expect(manifest.name).toBe("demo-skill");
    expect(manifest.description).toBe("带引号的描述");
    expect(manifest.allowedTools).toEqual(["read_paragraphs", "search_text"]);
  });

  it("空数组写法解析为无权限（默认拒绝）", () => {
    const raw = ["---", "name: demo", "description: d", "version: 1.0.0", "allowedTools: []", "permissions: []", "---", "正文"].join("\n");
    const { manifest, errors } = parseSkillMarkdown(raw);
    expect(errors).toEqual([]);
    expect(manifest.allowedTools).toEqual([]);
    expect(manifest.permissions).toEqual([]);
  });

  it("缺少开头的 --- 报错", () => {
    const { manifest, errors } = parseSkillMarkdown("# 只有正文");
    expect(errors[0]).toContain("缺少 YAML frontmatter");
    expect(manifest.body).toBe("# 只有正文");
  });

  it("frontmatter 未闭合报错", () => {
    const { errors } = parseSkillMarkdown("---\nname: demo\n正文");
    expect(errors[0]).toContain("未闭合");
  });

  it("缺少必填字段时逐条报错", () => {
    const raw = ["---", "name: demo", "---", "正文"].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors).toContain("缺少必填字段 description");
    expect(errors).toContain("缺少必填字段 version");
  });

  it("name 非法字符报错", () => {
    const raw = ["---", "name: 中文名", "description: d", "version: 1.0.0", "---", "正文"].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("必须以字母开头"))).toBe(true);
  });

  it("version 非语义化版本报错", () => {
    const raw = ["---", "name: demo", "description: d", "version: v1", "---", "正文"].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("语义化版本"))).toBe(true);
  });

  it("未知权限报错", () => {
    const raw = ["---", "name: demo", "description: d", "version: 1.0.0", "permissions:", "  - superuser", "---", "正文"].join("\n");
    const { errors, manifest } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("未知权限"))).toBe(true);
    expect(manifest.permissions).toEqual([]);
  });

  it("未知键报错（拼错的 allowedTool 不会静默变成无工具）", () => {
    const raw = ["---", "name: demo", "description: d", "version: 1.0.0", "allowedTool:", "  - read_paragraphs", "---", "正文"].join("\n");
    const { errors, manifest } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("未知键"))).toBe(true);
    expect(manifest.allowedTools).toEqual([]);
  });

  it("无归属的列表项报错", () => {
    const raw = ["---", "  - orphan", "name: demo", "description: d", "version: 1.0.0", "---", "正文"].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("没有所属的键"))).toBe(true);
  });

  it("无法解析的行报错", () => {
    const raw = ["---", "name: demo", "这不是键值对", "---", "正文"].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("无法解析"))).toBe(true);
  });

  it("正文为空报错", () => {
    const raw = ["---", "name: demo", "description: d", "version: 1.0.0", "---", "   "].join("\n");
    const { errors } = parseSkillMarkdown(raw);
    expect(errors.some((e) => e.includes("正文为空"))).toBe(true);
  });

  it("容忍 BOM 与 CRLF", () => {
    const raw = "\uFEFF" + VALID.replace(/\n/g, "\r\n");
    const { manifest, errors } = parseSkillMarkdown(raw);
    expect(errors).toEqual([]);
    expect(manifest.name).toBe("citation-formatting");
  });

  it("注释被剥离但 URL 里的 # 保留", () => {
    const raw = ["---", "name: demo # 名字", "description: 见 https://example.com/a#b", "version: 1.0.0", "---", "正文"].join("\n");
    const { manifest } = parseSkillMarkdown(raw);
    expect(manifest.name).toBe("demo");
    expect(manifest.description).toContain("#b");
  });

  it("重复工具名去重", () => {
    const raw = ["---", "name: demo", "description: d", "version: 1.0.0", "allowedTools:", "  - a_tool", "  - a_tool", "---", "正文"].join("\n");
    const { manifest } = parseSkillMarkdown(raw);
    expect(manifest.allowedTools).toEqual(["a_tool"]);
  });
});

describe("validateSkill", () => {
  it("合法 manifest 通过", () => {
    expect(validateSkill(manifestOf())).toEqual({ ok: true, errors: [] });
  });

  it("空 name / description / body 报错", () => {
    const result = validateSkill(manifestOf({ name: "", description: " ", body: "  " }));
    expect(result.ok).toBe(false);
    expect(result.errors.length).toBeGreaterThanOrEqual(3);
  });

  it("allowedTools 重复报错", () => {
    const result = validateSkill(manifestOf({ allowedTools: ["a", "a"] }));
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("重复"))).toBe(true);
  });

  it("allowedTools 含空字符串报错", () => {
    const result = validateSkill(manifestOf({ allowedTools: ["  "] }));
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("空工具名"))).toBe(true);
  });

  it("allowedTools 非数组报错", () => {
    const bad = { ...manifestOf(), allowedTools: "read_paragraphs" } as unknown as SkillManifest;
    expect(validateSkill(bad).errors).toContain("allowedTools 必须是数组");
  });

  it("permissions 非数组或含未知值报错", () => {
    const badArray = { ...manifestOf(), permissions: "read-document" } as unknown as SkillManifest;
    expect(validateSkill(badArray).errors).toContain("permissions 必须是数组");
    const badValue = { ...manifestOf(), permissions: ["admin"] } as unknown as SkillManifest;
    expect(validateSkill(badValue).errors.some((e) => e.includes("未知权限"))).toBe(true);
  });

  it("未知 source 报错", () => {
    const bad = { ...manifestOf(), source: "unknown" } as unknown as SkillManifest;
    expect(validateSkill(bad).errors.some((e) => e.includes("未知 source"))).toBe(true);
  });

  it("version 非法报错", () => {
    expect(validateSkill(manifestOf({ version: "1.0" })).ok).toBe(false);
  });
});

describe("imported 默认拒绝", () => {
  it("applyImportPolicy 清空 imported 的权限与工具", () => {
    const imported = applyImportPolicy(manifestOf({ source: "imported" }));
    expect(imported.allowedTools).toEqual([]);
    expect(imported.permissions).toEqual([]);
  });

  it("已清空的 imported 原样返回（不产生新对象）", () => {
    const empty = manifestOf({ source: "imported", allowedTools: [], permissions: [] });
    expect(applyImportPolicy(empty)).toBe(empty);
  });

  it("builtin / user 不受影响", () => {
    expect(applyImportPolicy(manifestOf({ source: "builtin" })).allowedTools).toEqual(["read_paragraphs"]);
    expect(applyImportPolicy(manifestOf({ source: "user" })).allowedTools).toEqual(["read_paragraphs"]);
  });

  it("withSource 会施加 imported 策略", () => {
    expect(withSource(manifestOf(), "imported").allowedTools).toEqual([]);
    expect(withSource(manifestOf(), "builtin").allowedTools).toEqual(["read_paragraphs"]);
  });
});
