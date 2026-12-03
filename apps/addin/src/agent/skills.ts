/**
 * 内置 Skill 的加载与选择。
 *
 * 为什么需要这一步：`packages/extensions/skills/` 下已经有三份写得相当好的
 * 中文排版知识（引用上标、学位论文版式、页面留白诊断），
 * 但它们**从来没有被任何代码读取过**——模型拿到的只有工具描述，
 * 拿不到"小四号等于 12pt"、"上标必须在段落样式之后应用"这类关键知识。
 *
 * 为什么用打包而不是运行时读盘：任务窗格跑在 WebView2 里，**没有文件系统**。
 * Vite 的 `?raw` 在构建时把 Markdown 内联成字符串，运行时零 IO。
 *
 * 为什么 Skill 值得存在：`set_superscript` 的工具描述只说了"设上标"，
 * 但真正决定成败的是顺序——先套样式再上标，否则样式会把上标覆盖回正常。
 * 这种知识写在工具描述里会让所有 27 个工具都变得臃肿；
 * 写成按需注入的 Skill，只在相关请求时才占上下文。
 */

import { parseSkillMarkdown, validateSkill, withSource } from "@word-agent/extensions/skills";
import type { SkillManifest } from "@word-agent/extensions/skills";

import citationFormatting from "../../../../packages/extensions/skills/citation-formatting.md?raw";
import thesisLayout from "../../../../packages/extensions/skills/thesis-layout.md?raw";
import pageDiagnosis from "../../../../packages/extensions/skills/page-diagnosis.md?raw";

/** 内置 Skill 的原始 Markdown。新增文件时在这里登记。 */
const RAW_SKILLS: ReadonlyArray<{ id: string; raw: string }> = [
  { id: "citation-formatting", raw: citationFormatting },
  { id: "thesis-layout", raw: thesisLayout },
  { id: "page-diagnosis", raw: pageDiagnosis },
];

/**
 * 解析并校验内置 Skill。
 *
 * 校验失败的 Skill 被**跳过**而不是让整个应用崩溃：
 * 一个 Markdown 文件的 frontmatter 写错不该导致任务窗格打不开。
 * 但失败信息会通过返回值暴露给诊断页，而不是静默吞掉。
 */
export function loadBuiltinSkills(): { skills: SkillManifest[]; errors: Array<{ id: string; errors: string[] }> } {
  const skills: SkillManifest[] = [];
  const errors: Array<{ id: string; errors: string[] }> = [];

  for (const entry of RAW_SKILLS) {
    const parsed = parseSkillMarkdown(entry.raw);
    if (parsed.errors.length > 0) {
      errors.push({ id: entry.id, errors: parsed.errors });
      continue;
    }
    const manifest = withSource(parsed.manifest, "builtin");
    const validation = validateSkill(manifest);
    if (!validation.ok) {
      errors.push({ id: entry.id, errors: validation.errors });
      continue;
    }
    skills.push(manifest);
  }

  return { skills, errors };
}

/**
 * 模块级内置 Skill。
 *
 * 在模块加载时解析一次即可：Skill 内容是构建期内联的常量，不会变。
 * 每次请求重新解析只会白白消耗 CPU。
 */
export const BUILTIN_SKILLS: SkillManifest[] = loadBuiltinSkills().skills;

/** 内置 Skill 的解析错误，供诊断页展示（正常情况下应为空）。 */
export const BUILTIN_SKILL_ERRORS = loadBuiltinSkills().errors;

/**
 * 判断一个 Skill 是否与本次请求相关。
 *
 * 为什么不用向量检索：Skill 只有三份，每份的 `description` 已经写明了触发词
 * （"引用""上标""参考文献角标"）。向量检索要为三个文档引入 embedding 调用、
 * 增加延迟与不确定性，收益为零。
 *
 * 匹配策略：把 description 里的中文词组与用户输入做包含判断。
 * 中文没有空格分词，所以不能用英文那套按词匹配。
 */
export function selectSkills(skills: SkillManifest[], userText: string): SkillManifest[] {
  const text = userText.toLowerCase();
  if (text.trim().length === 0) return [];

  return skills.filter((skill) => {
    /*
     * 触发词来自 Skill 自己的 description：约定写成
     * "当用户提到"引用""上标"…时使用"。这里把引号里的词抽出来。
     *
     * 从 description 抽取而不是在代码里硬编码一份词表：
     * 硬编码意味着新增 Skill 时要改两处，而漏改的表现是"这个 Skill 从不生效"。
     */
    const quoted = [...skill.description.matchAll(/[“"]([^”"]{2,12})[”"]/g)].map((m) => m[1]!);
    const candidates = quoted.length > 0 ? quoted : [skill.name];
    return candidates.some((word) => text.includes(word.toLowerCase()));
  });
}

/**
 * 把选中的 Skill 正文拼成一段注入到系统提示里的文本。
 *
 * 为什么限制总长度：Skill 正文加起来有一万多字，全塞进系统提示会挤占
 * 真正重要的上下文（文档结构、工具结果）。只注入**相关**的 Skill，
 * 并且单次最多两份——再多就说明用户的需求本身该拆开问。
 */
export const MAX_SKILLS_PER_TURN = 2;
export const MAX_SKILL_CHARS = 6000;

export function buildSkillContext(skills: SkillManifest[]): string {
  if (skills.length === 0) return "";
  const chosen = skills.slice(0, MAX_SKILLS_PER_TURN);
  const blocks: string[] = ["以下是与本次请求相关的操作规范，请严格遵循："];
  let used = 0;
  for (const skill of chosen) {
    const body = skill.body.trim();
    if (used + body.length > MAX_SKILL_CHARS) {
      // 截断而不是跳过：前半部分通常包含"适用场景"与"步骤"，那是最有用的。
      const remaining = MAX_SKILL_CHARS - used;
      if (remaining > 200) {
        blocks.push(`### Skill: ${skill.name}\n${body.slice(0, remaining)}…`);
        used += remaining;
      }
      break;
    }
    /*
     * 标题用 "### Skill: name" 而不是 "## name"：
     * Skill 正文自己带 "## 适用场景" 这类二级标题，两者混在一起时
     * 调用方（和用户）都分不清哪一行是 Skill 边界。
     */
    blocks.push(`### Skill: ${skill.name}\n${body}`);
    used += body.length;
  }
  return blocks.join("\n\n");
}
