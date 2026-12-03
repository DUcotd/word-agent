import { describe, expect, it } from "vitest";
import { SkillRegistry, requiredPermissionsForTool } from "./registry.js";
import type { SkillManifest } from "./types.js";

function skill(overrides: Partial<SkillManifest> = {}): SkillManifest {
  return {
    name: "demo",
    description: "演示",
    version: "1.0.0",
    allowedTools: ["read_paragraphs"],
    permissions: ["read-document"],
    body: "# 正文",
    source: "user",
    ...overrides,
  };
}

describe("SkillRegistry 注册", () => {
  it("register 后可 list / get", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    expect(registry.list()).toHaveLength(1);
    expect(registry.get("demo")?.name).toBe("demo");
  });

  it("同名覆盖", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    registry.register(skill({ version: "1.1.0" }));
    expect(registry.list()).toHaveLength(1);
    expect(registry.get("demo")?.version).toBe("1.1.0");
  });

  it("非法 Skill 抛出带 code 的错误", () => {
    const registry = new SkillRegistry();
    try {
      registry.register(skill({ name: "非法名" }));
      throw new Error("应当抛出");
    } catch (error) {
      const err = error as Error & { code?: string; errors?: string[] };
      expect(err.name).toBe("InvalidSkillError");
      expect(err.code).toBe("InvalidSkill");
      expect(err.errors?.length).toBeGreaterThan(0);
    }
  });

  it("registerAll 原子性：有一个非法则全部不注册", () => {
    const registry = new SkillRegistry();
    expect(() => registry.registerAll([skill(), skill({ name: "bad name" })])).toThrow();
    expect(registry.list()).toHaveLength(0);
  });

  it("registerAll 全部合法时全部注册", () => {
    const registry = new SkillRegistry();
    registry.registerAll([skill({ name: "a-skill" }), skill({ name: "b-skill" })]);
    expect(registry.list().map((s) => s.name).sort()).toEqual(["a-skill", "b-skill"]);
  });

  it("imported 注册后权限被清空", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ source: "imported" }));
    expect(registry.get("demo")?.allowedTools).toEqual([]);
    expect(registry.authorize("demo", "read_paragraphs")).toBe(false);
  });

  it("list 返回拷贝，外部修改不影响注册表", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    const list = registry.list();
    list[0]?.allowedTools.push("delete_range");
    expect(registry.get("demo")?.allowedTools).toEqual(["read_paragraphs"]);
  });

  it("unregister 删除", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    expect(registry.unregister("demo")).toBe(true);
    expect(registry.unregister("demo")).toBe(false);
    expect(registry.list()).toHaveLength(0);
  });
});

describe("SkillRegistry.authorize", () => {
  it("白名单内且权限匹配 → true", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    expect(registry.authorize("demo", "read_paragraphs")).toBe(true);
  });

  it("越权工具 → false", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    expect(registry.authorize("demo", "delete_range")).toBe(false);
  });

  it("未注册 Skill → false", () => {
    const registry = new SkillRegistry();
    expect(registry.authorize("nope", "read_paragraphs")).toBe(false);
  });

  it("空工具名 → false", () => {
    const registry = new SkillRegistry();
    registry.register(skill());
    expect(registry.authorize("demo", "   ")).toBe(false);
  });

  it("声明了写工具但没声明 write-document → false", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ allowedTools: ["set_superscript"], permissions: ["read-document"] }));
    expect(registry.authorize("demo", "set_superscript")).toBe(false);
  });

  it("声明了写工具且声明 write-document → true", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ allowedTools: ["set_superscript"], permissions: ["write-document"] }));
    expect(registry.authorize("demo", "set_superscript")).toBe(true);
  });

  it("allowedTools 为空 → 全部拒绝", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ allowedTools: [], permissions: [] }));
    expect(registry.authorize("demo", "read_paragraphs")).toBe(false);
  });

  it("export_pdf 需要 filesystem 权限", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ allowedTools: ["export_pdf"], permissions: ["read-document"] }));
    expect(registry.authorize("demo", "export_pdf")).toBe(false);
    registry.register(skill({ allowedTools: ["export_pdf"], permissions: ["read-document", "filesystem"] }));
    expect(registry.authorize("demo", "export_pdf")).toBe(true);
  });

  it("allowedTools(name) 过滤掉权限不足的工具", () => {
    const registry = new SkillRegistry();
    registry.register(skill({ allowedTools: ["read_paragraphs", "set_superscript"], permissions: ["read-document"] }));
    expect(registry.allowedTools("demo")).toEqual(["read_paragraphs"]);
    expect(registry.allowedTools("nope")).toEqual([]);
  });
});

describe("requiredPermissionsForTool", () => {
  it("读工具只需要 read-document", () => {
    expect(requiredPermissionsForTool("get_document_info")).toEqual(["read-document"]);
    expect(requiredPermissionsForTool("scan_citations")).toEqual(["read-document"]);
  });

  it("写工具需要 write-document", () => {
    expect(requiredPermissionsForTool("set_superscript")).toEqual(["write-document"]);
    expect(requiredPermissionsForTool("delete_range")).toEqual(["write-document"]);
  });

  it("导出工具额外需要 filesystem", () => {
    expect(requiredPermissionsForTool("export_pdf")).toEqual(["read-document", "filesystem"]);
  });

  it("网络工具额外需要 network", () => {
    expect(requiredPermissionsForTool("fetch_url")).toContain("network");
  });
});

describe("SkillRegistry.match", () => {
  const citation = skill({
    name: "citation-formatting",
    description: "把正文中的文献引用标记改成上标格式",
    allowedTools: ["scan_citations"],
    body: "# 引用上标\n处理 [1] 这样的角标。",
  });
  const thesis = skill({
    name: "thesis-layout",
    description: "按中文学位论文规范排版整篇文档",
    allowedTools: ["apply_style"],
    body: "# 论文排版\n页边距与标题层级。",
  });
  const diagnosis = skill({
    name: "page-diagnosis",
    description: "诊断文档分页异常与页面底部留白",
    allowedTools: ["measure_page_gaps"],
    body: "# 分页诊断\n表格跨页与孤立标题。",
  });

  it("按描述匹配到最相关的 Skill", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation, thesis, diagnosis]);
    const hits = registry.match("帮我把引用改成上标");
    expect(hits[0]?.name).toBe("citation-formatting");
  });

  it("论文相关任务匹配 thesis-layout", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation, thesis, diagnosis]);
    expect(registry.match("按学位论文规范排版")[0]?.name).toBe("thesis-layout");
  });

  it("分页任务匹配 page-diagnosis", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation, thesis, diagnosis]);
    expect(registry.match("这一页底部留白太多，分页有问题")[0]?.name).toBe("page-diagnosis");
  });

  it("limit 生效", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation, thesis, diagnosis]);
    expect(registry.match("引用 排版 分页", 2)).toHaveLength(2);
  });

  it("空任务或无匹配返回空数组", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation]);
    expect(registry.match("")).toEqual([]);
    expect(registry.match("量子力学")).toEqual([]);
  });

  it("limit=0 返回空数组", () => {
    const registry = new SkillRegistry();
    registry.registerAll([citation]);
    expect(registry.match("引用", 0)).toEqual([]);
  });

  it("同分时结果稳定（按名字排序）", () => {
    const registry = new SkillRegistry();
    registry.registerAll([
      skill({ name: "b-skill", description: "完全一样的描述", body: "正文" }),
      skill({ name: "a-skill", description: "完全一样的描述", body: "正文" }),
    ]);
    expect(registry.match("完全一样的描述").map((s) => s.name)).toEqual(["a-skill", "b-skill"]);
  });
});
