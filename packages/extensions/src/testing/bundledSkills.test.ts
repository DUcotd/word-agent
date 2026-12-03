import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { loadSkillsFromDirectory } from "../skills/loader.js";
import { SkillRegistry } from "../skills/registry.js";
import { validateSkill } from "../skills/parse.js";

/** 仓库自带的示例 Skill 目录（packages/extensions/skills）。 */
const SKILLS_DIR = fileURLToPath(new URL("../../skills", import.meta.url));

describe("仓库自带示例 Skill", () => {
  it("三个示例 Skill 全部通过解析与校验", async () => {
    const skills = await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false });
    expect(skills.map((s) => s.name).sort()).toEqual(["citation-formatting", "page-diagnosis", "thesis-layout"]);
    for (const skill of skills) {
      expect(validateSkill(skill).ok).toBe(true);
      expect(skill.source).toBe("user");
      expect(skill.permissions).toContain("read-document");
    }
  });

  it("示例 Skill 声明的工具都在自身权限范围内", async () => {
    const registry = new SkillRegistry();
    registry.registerAll(await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false }));
    for (const skill of registry.list()) {
      expect(registry.allowedTools(skill.name).length).toBeGreaterThan(0);
    }
  });

  it("示例 Skill 能被对应的任务描述匹配到", async () => {
    const registry = new SkillRegistry();
    registry.registerAll(await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false }));
    expect(registry.match("把正文里的引用改成上标")[0]?.name).toBe("citation-formatting");
    expect(registry.match("按学位论文规范排版")[0]?.name).toBe("thesis-layout");
    expect(registry.match("表格跨页了，页面底部留白很大")[0]?.name).toBe("page-diagnosis");
  });
});
