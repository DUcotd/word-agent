import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import {
  MAX_SKILL_CHARS,
  MAX_SKILLS_PER_TURN,
  buildBuiltinSkills,
  buildSkillContext,
  loadBuiltinSkills,
  selectSkills,
  type BuiltinSkillRaw,
} from "./builtin.js";
import { parseSkillMarkdown } from "./parse.js";
import { withSource } from "./parse.js";
import type { SkillManifest } from "./types.js";

/**
 * Skill 的价值全在"按需注入"：
 *
 * - 全量注入 → 系统提示被一万多字的中文排版规范挤满，文档结构反而被挤掉；
 * - 从不注入 → 模型只知道 set_superscript 存在，不知道"上标必须在段落样式之后应用"，
 *   于是先上标再套样式，上标被样式覆盖回正常，用户看到"改完没变"。
 *
 * 内核不 import Vite ?raw：测试在 Node 下直接从 packages/engine/skills 读
 * 三份真实 Markdown（构建产物中不包含任何文件 IO）。
 */
function rawBuiltin(id: string): BuiltinSkillRaw {
  const file = fileURLToPath(new URL("../../skills/" + id + ".md", import.meta.url));
  return { id, raw: readFileSync(file, "utf8") };
}

const RAW_SKILLS: BuiltinSkillRaw[] = [
  rawBuiltin("citation-formatting"),
  rawBuiltin("thesis-layout"),
  rawBuiltin("page-diagnosis"),
];

function builtins(): SkillManifest[] {
  return buildBuiltinSkills(RAW_SKILLS).skills;
}

describe("内置 Skill 加载（buildBuiltinSkills / loadBuiltinSkills）", () => {
  it("三份内置 Skill 都被解析出来", () => {
    const { skills, errors } = buildBuiltinSkills(RAW_SKILLS);
    expect(errors).toEqual([]);
    expect(skills.length).toBe(3);
    expect(skills.map((s) => s.name).sort()).toEqual([
      "citation-formatting",
      "page-diagnosis",
      "thesis-layout",
    ]);
  });

  it("loadBuiltinSkills 是同一纯逻辑的兼容名", () => {
    expect(loadBuiltinSkills(RAW_SKILLS)).toEqual(buildBuiltinSkills(RAW_SKILLS));
    expect(loadBuiltinSkills(RAW_SKILLS).errors).toEqual([]);
  });

  it("每份 Skill 都有正文与允许的工具清单", () => {
    for (const skill of builtins()) {
      expect(skill.body.trim().length, skill.name).toBeGreaterThan(100);
      expect(skill.allowedTools.length, skill.name).toBeGreaterThan(0);
      expect(skill.source).toBe("builtin");
    }
  });

  it("Skill 正文里真的带着关键知识（不是空壳）", () => {
    const citation = builtins().find((s) => s.name === "citation-formatting")!;
    // 这条顺序约束是 citation Skill 最有价值的部分：上标必须在样式之后。
    expect(citation.body).toContain("上标");
    expect(citation.body).toMatch(/set_superscript/);
  });

  it("坏 Markdown 被跳过并报告 id + errors，不影响其余 Skill", () => {
    const broken: BuiltinSkillRaw = { id: "broken", raw: "---\nname: demo\n---\n正文" };
    const result = buildBuiltinSkills([broken, RAW_SKILLS[0]!]);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.id).toBe("broken");
    expect(result.errors[0]?.errors).toContain("缺少必填字段 description");
    expect(result.skills.map((s) => s.name)).toEqual(["citation-formatting"]);
  });

  it("能解析并校验但 frontmatter 不合法的 Skill 走 validateSkill 分支被跳过", () => {
    // parse 报错优先 → errors 来自 parse；这个用例确保 errors 形状统一为 {id, errors[]}。
    const invalid: BuiltinSkillRaw = { id: "weird", raw: "---\nname: X\n---\n" };
    const result = buildBuiltinSkills([invalid]);
    expect(result.skills).toEqual([]);
    expect(result.errors[0]?.id).toBe("weird");
    expect(result.errors[0]?.errors.length).toBeGreaterThan(0);
  });

  it("空输入返回空列表", () => {
    expect(buildBuiltinSkills([])).toEqual({ skills: [], errors: [] });
  });
});

describe("按请求选择 Skill", () => {
  it("提到上标时选中引用格式化", () => {
    const selected = selectSkills(builtins(), "把正文里的 [1] 设成上标，参考文献不要动");
    expect(selected.map((s) => s.name)).toContain("citation-formatting");
  });

  it("提到引用时也选中引用格式化", () => {
    expect(selectSkills(builtins(), "检查一下引用格式").map((s) => s.name)).toContain("citation-formatting");
  });

  it("提到留白时选中页面诊断", () => {
    expect(selectSkills(builtins(), "看看第 5 页为什么留白这么多").map((s) => s.name)).toContain("page-diagnosis");
  });

  it("提到学位论文规范时选中学位论文排版", () => {
    // 触发词来自 Skill 自己的 description："论文排版""毕业论文格式""学位论文规范"。
    // "论文"这个词太宽（"这篇论文讲了什么"也会命中），所以没有作为触发词。
    expect(selectSkills(builtins(), "按学位论文规范排版整篇文档").map((s) => s.name)).toContain("thesis-layout");
  });

  it("无关请求不注入任何 Skill（避免挤占上下文）", () => {
    expect(selectSkills(builtins(), "今天天气怎么样")).toEqual([]);
  });

  it("空输入不注入", () => {
    expect(selectSkills(builtins(), "   ")).toEqual([]);
  });

  it("一条消息同时命中多个时全部返回（由 buildSkillContext 截断）", () => {
    const selected = selectSkills(builtins(), "把论文里的引用设成上标，并检查页面留白");
    expect(selected.length).toBeGreaterThanOrEqual(2);
  });

  it("description 没有引号词组时退回用 Skill 名匹配（大小写不敏感）", () => {
    const custom: SkillManifest = {
      name: "custom-skill", description: "无引号描述", version: "1.0.0",
      allowedTools: [], permissions: [], body: "正文", source: "user",
    };
    expect(selectSkills([custom], "请用 CUSTOM-SKILL 处理")).toEqual([custom]);
    expect(selectSkills([custom], "无关")).toEqual([]);
  });
});

describe("拼装 Skill 上下文", () => {
  it("没有 Skill 时返回空串（不产生噪音）", () => {
    expect(buildSkillContext([])).toBe("");
  });

  it("单份 Skill 被完整注入", () => {
    const citation = builtins().find((s) => s.name === "citation-formatting")!;
    const context = buildSkillContext([citation]);
    expect(context).toContain("citation-formatting");
    expect(context).toContain("操作规范");
    expect(context.length).toBeGreaterThan(200);
  });

  it("总长度受上限约束（不能让 Skill 挤掉文档上下文）", () => {
    const context = buildSkillContext(builtins());
    // 加上标题与说明的开销，留一点余量。
    expect(context.length).toBeLessThan(MAX_SKILL_CHARS + 500);
  });

  it("最多只注入两份（三份以上说明需求该拆开问）", () => {
    const context = buildSkillContext(builtins());
    // Skill 正文自带 "## 适用场景" 之类的标题，所以边界必须用独有的前缀标记。
    const headers = context.match(/^### Skill: /gm) ?? [];
    expect(headers.length).toBe(MAX_SKILLS_PER_TURN);
    expect(MAX_SKILLS_PER_TURN).toBe(2);
  });

  it("超长 Skill 被截断而不是整份丢弃（前半部分有适用场景与步骤）", () => {
    const huge: SkillManifest = {
      name: "huge",
      description: "x",
      version: "1.0.0",
      allowedTools: [],
      permissions: [],
      body: "步骤一。".repeat(3000),
      source: "builtin",
    };
    const context = buildSkillContext([huge]);
    expect(context).toContain("huge");
    expect(context.length).toBeLessThan(MAX_SKILL_CHARS + 500);
  });

  it("超出上限但剩余预算不足 200 字符时停止追加下一份（不产生无意义残片）", () => {
    const first: SkillManifest = {
      name: "first", description: "x", version: "1.0.0", allowedTools: [], permissions: [],
      body: "a".repeat(MAX_SKILL_CHARS - 100), source: "user",
    };
    const second: SkillManifest = {
      name: "second", description: "x", version: "1.0.0", allowedTools: [], permissions: [],
      body: "b".repeat(500), source: "user",
    };
    const context = buildSkillContext([first, second]);
    expect(context).toContain("first");
    expect(context).not.toContain("### Skill: second");
  });
});

describe("Skill 来源策略（withSource / parse）", () => {
  it("内置 Skill 解析后 source 为 builtin（即使 parse 默认是 user）", () => {
    const parsed = parseSkillMarkdown(RAW_SKILLS[0]!.raw);
    expect(parsed.manifest.source).toBe("user");
    expect(withSource(parsed.manifest, "builtin").source).toBe("builtin");
  });

  it("imported 来源默认拒绝：清空允许工具与权限", () => {
    const manifest: SkillManifest = {
      name: "imported-skill", description: "x", version: "1.0.0",
      allowedTools: ["set_superscript"], permissions: ["write-document"], body: "正文", source: "user",
    };
    expect(withSource(manifest, "imported")).toMatchObject({ source: "imported", allowedTools: [], permissions: [] });
  });
});
