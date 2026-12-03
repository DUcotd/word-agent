import { describe, expect, it } from "vitest";
import { BUILTIN_SKILLS, BUILTIN_SKILL_ERRORS, MAX_SKILL_CHARS, buildSkillContext, loadBuiltinSkills, selectSkills } from "./skills.js";

/**
 * Skill 的价值全在"按需注入"：
 *
 * - 全量注入 → 系统提示被一万多字的中文排版规范挤满，文档结构反而被挤掉；
 * - 从不注入 → 模型只知道 set_superscript 存在，不知道"上标必须在段落样式之后应用"，
 *   于是先上标再套样式，上标被样式覆盖回正常，用户看到"改完没变"。
 *
 * 所以这里测的核心是"该注入的注入了，不该注入的没注入"。
 */

describe("内置 Skill 加载", () => {
  it("三份内置 Skill 都被解析出来", () => {
    expect(BUILTIN_SKILLS.length).toBe(3);
    expect(BUILTIN_SKILLS.map((s) => s.name).sort()).toEqual([
      "citation-formatting",
      "page-diagnosis",
      "thesis-layout",
    ]);
  });

  it("没有解析错误（frontmatter 写错会让 Skill 静默失效）", () => {
    expect(BUILTIN_SKILL_ERRORS).toEqual([]);
    expect(loadBuiltinSkills().errors).toEqual([]);
  });

  it("每份 Skill 都有正文与允许的工具清单", () => {
    for (const skill of BUILTIN_SKILLS) {
      expect(skill.body.trim().length, skill.name).toBeGreaterThan(100);
      expect(skill.allowedTools.length, skill.name).toBeGreaterThan(0);
      expect(skill.source).toBe("builtin");
    }
  });

  it("Skill 正文里真的带着关键知识（不是空壳）", () => {
    const citation = BUILTIN_SKILLS.find((s) => s.name === "citation-formatting")!;
    // 这条顺序约束是 citation Skill 最有价值的部分：上标必须在样式之后。
    expect(citation.body).toContain("上标");
    expect(citation.body).toMatch(/set_superscript/);
  });
});

describe("按请求选择 Skill", () => {
  it("提到上标时选中引用格式化", () => {
    const selected = selectSkills(BUILTIN_SKILLS, "把正文里的 [1] 设成上标，参考文献不要动");
    expect(selected.map((s) => s.name)).toContain("citation-formatting");
  });

  it("提到引用时也选中引用格式化", () => {
    expect(selectSkills(BUILTIN_SKILLS, "检查一下引用格式").map((s) => s.name)).toContain("citation-formatting");
  });

  it("提到留白时选中页面诊断", () => {
    const selected = selectSkills(BUILTIN_SKILLS, "看看第 5 页为什么留白这么多");
    expect(selected.map((s) => s.name)).toContain("page-diagnosis");
  });

  it("提到学位论文规范时选中学位论文排版", () => {
    // 触发词来自 Skill 自己的 description："论文排版""毕业论文格式""学位论文规范"。
    // "论文"这个词太宽（"这篇论文讲了什么"也会命中），所以没有作为触发词。
    expect(selectSkills(BUILTIN_SKILLS, "按学位论文规范排版整篇文档").map((s) => s.name)).toContain("thesis-layout");
  });

  it("无关请求不注入任何 Skill（避免挤占上下文）", () => {
    expect(selectSkills(BUILTIN_SKILLS, "今天天气怎么样")).toEqual([]);
  });

  it("空输入不注入", () => {
    expect(selectSkills(BUILTIN_SKILLS, "   ")).toEqual([]);
  });

  it("一条消息同时命中多个时全部返回（由 buildSkillContext 截断）", () => {
    const selected = selectSkills(BUILTIN_SKILLS, "把论文里的引用设成上标，并检查页面留白");
    expect(selected.length).toBeGreaterThanOrEqual(2);
  });
});

describe("拼装 Skill 上下文", () => {
  it("没有 Skill 时返回空串（不产生噪音）", () => {
    expect(buildSkillContext([])).toBe("");
  });

  it("单份 Skill 被完整注入", () => {
    const citation = BUILTIN_SKILLS.find((s) => s.name === "citation-formatting")!;
    const context = buildSkillContext([citation]);
    expect(context).toContain("citation-formatting");
    expect(context).toContain("操作规范");
    expect(context.length).toBeGreaterThan(200);
  });

  it("总长度受上限约束（不能让 Skill 挤掉文档上下文）", () => {
    const context = buildSkillContext(BUILTIN_SKILLS);
    // 加上标题与说明的开销，留一点余量。
    expect(context.length).toBeLessThan(MAX_SKILL_CHARS + 500);
  });

  it("最多只注入两份（三份以上说明需求该拆开问）", () => {
    const context = buildSkillContext(BUILTIN_SKILLS);
    // Skill 正文自带 "## 适用场景" 之类的标题，所以边界必须用独有的前缀标记。
    const headers = context.match(/^### Skill: /gm) ?? [];
    expect(headers.length).toBe(2);
  });

  it("超长 Skill 被截断而不是整份丢弃（前半部分有适用场景与步骤）", () => {
    const huge = {
      name: "huge",
      description: "x",
      version: "1.0.0",
      allowedTools: [],
      permissions: [],
      body: "步骤一。".repeat(3000),
      source: "builtin" as const,
    };
    const context = buildSkillContext([huge]);
    expect(context).toContain("huge");
    expect(context.length).toBeLessThan(MAX_SKILL_CHARS + 500);
  });
});
